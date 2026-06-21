"""
Requisitos:
    pip install PyQt5 python-docx google-cloud-aiplatform google-cloud-storage
    Coloca tu archivo de credenciales en: `claves.json` (junto a este script).
"""

import sys
import os
import time
import threading
import subprocess
import tempfile
import re
from pathlib import Path
from datetime import datetime
import warnings

# Ignorar los warnings de deprecación internos del SDK de Vertex AI
warnings.filterwarnings("ignore", category=UserWarning, module="vertexai")

# ── GUI ────────────────────────────────────────────────────────────────────────
from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout,
    QPushButton, QLabel, QFileDialog, QMessageBox,
    QProgressBar, QGroupBox, QTextEdit
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont

# ── Word ───────────────────────────────────────────────────────────────────────
from docx import Document
from docx.shared import Pt, RGBColor

# ── Google Cloud (Vertex AI + GCS) ───────────────────────────────────────────
from google.cloud import storage
import vertexai
from vertexai.generative_models import GenerativeModel, Part, GenerationConfig
try:
    from vertexai.generative_models import ThinkingConfig  # Disponible en versiones nuevas
except Exception:
    ThinkingConfig = None


# ══════════════════════════════════════════════════════════════════════════════
# CONFIGURACIÓN
# ══════════════════════════════════════════════════════════════════════════════

PROJECT_ID = "gen-lang-client-0998718066"
BUCKET_NAME = " transcripcion-audios-empresa".strip()
LOCATION = "us-central1"

GCS_UPLOAD_PREFIX = "transcripcion/"
MODEL_NAME = "gemini-2.5-flash"
MINUTOS_BLOQUE = 10
SEGUNDOS_SOLAPAR= 360
MAX_OUTPUT_TOKENS = 8192
TOLERANCIA_INICIO_SEG = 240
TOLERANCIA_FIN_SEG = 240
USAR_CONTEXTO_PREVIO = False

# Segundos de espera entre llamadas a la API para evitar 429.
API_SLEEP_SECONDS = 15
# Reintentos máximos en caso de 429
MAX_RETRIES_429 = 5
BACKOFF_BASE_SECONDS = 60

if getattr(sys, "frozen", False):
    BASE_DIR = Path(os.path.dirname(sys.executable))
else:
    BASE_DIR = Path(__file__).parent
CREDENTIALS_PATH = BASE_DIR / "claves.json"
os.environ.setdefault("GOOGLE_APPLICATION_CREDENTIALS", str(CREDENTIALS_PATH))
if not CREDENTIALS_PATH.exists():
    raise FileNotFoundError(
        f"No se encontró `claves.json` en: {CREDENTIALS_PATH}. "
        f"Crea el archivo con tus credenciales de Google Cloud (Service Account)."
    )

MIME_TYPES = {
    ".mp3": "audio/mpeg",
    ".wav": "audio/wav",
    ".m4a": "audio/mp4",
    ".aac": "audio/aac",
    ".flac": "audio/flac",
    ".ogg": "audio/ogg",
}

PROMPT = """Transcribe el audio con diarización estricta. Hazlo como un transcriptor experto con capacidad de diarización avanzada. Transcribe el audio completo y no detengas la transcripción hasta que el audio llegue a su fin real.
Actúa como un transcriptor experto con capacidad de diarización avanzada. Tu objetivo es convertir el audio adjunto en texto siguiendo una literalidad absoluta, manteniendo el anonimato de los participantes y diferenciando roles funcionales.
1. Identificación de Roles y Diarización (Sin Nombres)
Jerarquía de Voces: Identifica y etiqueta únicamente mediante roles: [Moderador/a] (quien guía, pregunta o da turnos) y [Participante 1], [Participante 2], etc.
Prohibición de Nombres: Bajo ninguna circunstancia uses nombres propios en las etiquetas de los interlocutores, incluso si se mencionan en el audio. Mantén siempre el formato [Moderador/a] o [Participante X].
Fuentes Externas: Etiqueta clips o vídeos externos como [Audio de Vídeo]. Retoma la etiqueta del rol original inmediatamente después del clip.
Continuidad: No detengas la transcripción ante cambios de fuente de audio; transcribe todo el contenido hasta el último segundo real del archivo.
2. Formato y Marcas de Tiempo
Estructura Obligatoria: Cada cambio de turno debe seguir este formato exacto: [Participante X] HH:MM:SS: Texto literal...
Sincronización: Inserta la marca de tiempo al inicio de cada intervención.
3. Gestión de Solapamientos e Interrupciones
Transmisión Simultánea: Si dos personas hablan a la vez, transcribe a ambas. Abre un nuevo turno inmediatamente para cada una. No omitas frases por solapamiento.
Turnos Cortos: Registra intervenciones mínimas (ej: "Sí", "Claro", "Mmm") con su marca de tiempo correspondiente.
Ininteligibilidad: Si el solapamiento es indescifrable, escribe [Ininteligible por solapamiento - 00:00:00], intentando rescatar cualquier palabra suelta.
4. Literalidad Estricta y Estilo
Sin Filtros: Incluye muletillas (eh... mmm, ¿no?, ¿sabes?), tartamudeos, pausas y frases inacabadas.
Sin Correcciones: No corrijas la gramática, no limpies el lenguaje ni adaptes el estilo. El texto debe ser un espejo acústico fiel.
Acústica No Verbal: Indica los momentos de risas colectivas o individuales con el paréntesis (Se ríen) en el lugar exacto donde ocurran.
5. Silencios y Vacíos
Si existe un periodo de silencio, ruido sin habla, murmullos ininteligibles o música, SIMPLEMENTE OMITE ESE ESPACIO y salta a la siguiente marca de tiempo donde el habla real comience. ESTÁ ESTRICTAMENTE PROHIBIDO inventar texto o repetir frases en bucle para rellenar silencios.
6. Restricciones y Prohibiciones
Sin Análisis: Prohibido resumir, añadir notas de contexto o realizar despedidas o introducciones de IA.
Finalización: Detente en seco en el último segundo del audio. La transcripción DEBE continuar hasta que el archivo llegue a su fin real.
FORMATO INNEGOCIABLE: Absolutamente toda intervención debe comenzar con la etiqueta del rol entre corchetes y la marca de tiempo, ej: [Participante 1] 00:00:00: Texto...
Reglas definitivas:
- Conserva el OBLIGATORIO formato [Rol] HH:MM:SS: Texto
- No resumas ni omitas contenido hablado.
- Mantén muletillas, pausas y frases incompletas.
- No inventes nombres: usa solo [Participante 1], [Participante 2], etc.
- No inventes frases repetidas para llenar tiempo ni generar bucles.
"""


def crear_prompt_bloque(inicio_seg: int, duracion_seg: int, cola_anterior: str, strict: bool = False) -> str:
    prompt = PROMPT + "\n- Mantén los mismos IDs de participante que en fragmentos anteriores siempre que sea posible."
    if strict:
        prompt += (
            "\n- MODO ESTRICTO: Reintento por sospecha de pérdida de texto."
            "\n- Escucha con atención el tramo completo. Si hay habla, debes capturarla desde su inicio hasta su fin."
            "\n- Si, y solo si, el rango consiste puramente en silencios o ruido sin habla, está permitido devolver un texto corto o vacío; NUNCA inventes texto repetitivo para intentar 'cubrir' el rango."
        )
    if cola_anterior and USAR_CONTEXTO_PREVIO:
        prompt += (
            "\n\nContexto del final del fragmento anterior (para continuidad de participantes y estilo):\n"
            f"{cola_anterior}\n"
        )
    return prompt


def extract_text_from_chunk(chunk) -> str:
    pieces = []
    candidates = getattr(chunk, "candidates", None) or []
    for cand in candidates:
        content = getattr(cand, "content", None)
        parts = getattr(content, "parts", None) or []
        for part in parts:
            text = getattr(part, "text", None)
            if text:
                pieces.append(text)
    return "".join(pieces).strip()


def extraer_tiempos_segundos(text: str):
    timestamps = []
    for h, m, s in re.findall(r"(\d{2}):(\d{2}):(\d{2})", text):
        timestamps.append(int(h) * 3600 + int(m) * 60 + int(s))
    return timestamps


def tiene_bucle_repeticion(text: str) -> bool:
    line_re = re.compile(r"^\[[^\]]+\]\s+(\d{2}):(\d{2}):(\d{2}):\s*(.+)$")
    parsed = []
    for raw in text.splitlines():
        line = raw.strip()
        m = line_re.match(line)
        if not m:
            continue
        ts = int(m.group(1)) * 3600 + int(m.group(2)) * 60 + int(m.group(3))
        spoken = re.sub(r"\s+", " ", m.group(4).strip().lower())
        parsed.append((ts, spoken))

    if len(parsed) < 12:
        return False

    streak = 1
    max_streak = 1
    for i in range(1, len(parsed)):
        prev_ts, prev_text = parsed[i - 1]
        cur_ts, cur_text = parsed[i]
        same_text = cur_text == prev_text and len(cur_text) <= 40
        one_sec_step = (cur_ts - prev_ts) == 1
        if same_text and one_sec_step:
            streak += 1
            max_streak = max(max_streak, streak)
        else:
            streak = 1

    if max_streak >= 15:
        return True

    counts = {}
    for _, spoken in parsed:
        if len(spoken) <= 40:
            counts[spoken] = counts.get(spoken, 0) + 1
    if counts:
        dominant = max(counts.values())
        if dominant >= 20 and (dominant / len(parsed)) >= 0.45:
            return True
    return False


def cobertura_bloque_sospechosa(text: str, inicio_seg: int, duracion_seg: int) -> bool:
    if not text or len(text) < 120:
        return True
    if tiene_bucle_repeticion(text):
        return True
    timestamps = extraer_tiempos_segundos(text)
    if not timestamps:
        return len(text) < 350
    first_ts = min(timestamps)
    last_ts = max(timestamps)
    expected_start_max = inicio_seg + TOLERANCIA_INICIO_SEG
    expected_end_min = max(inicio_seg, inicio_seg + duracion_seg - TOLERANCIA_FIN_SEG)
    starts_too_late = first_ts > expected_start_max
    ends_too_early = last_ts < expected_end_min
    return starts_too_late or ends_too_early


def normalizar_texto_bloque(text: str, inicio_seg: int, duracion_seg: int) -> str:
    # Asegurar salto de línea.
    text = re.sub(r'\s*(\[[^\]]+\]\s*\d{2}:\d{2}(?::\d{2})?:?)', r'\n\1', text)
    
    # Desplazamiento de base de tiempos relativa (0-based) a offsets absolutos.
    timestamps = extraer_tiempos_segundos(text)
    if timestamps and inicio_seg > 0:
        def replacer(match):
            h = int(match.group(1))
            m = int(match.group(2))
            s = int(match.group(3))
            ts = h * 3600 + m * 60 + s
            new_ts = ts + inicio_seg
            nh = new_ts // 3600
            nm = (new_ts % 3600) // 60
            ns = new_ts % 60
            return f"{nh:02d}:{nm:02d}:{ns:02d}"
        text = re.sub(r"(\d{2}):(\d{2}):(\d{2})", replacer, text)
            
    min_ts = max(0, inicio_seg - TOLERANCIA_INICIO_SEG)
    max_ts = inicio_seg + duracion_seg + TOLERANCIA_FIN_SEG
    cleaned = []
    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            continue
        if line in {"[", "]"}:
            continue
        if line.startswith("["):
            has_full_ts = re.search(r"\b\d{2}:\d{2}:\d{2}\b", line) is not None
            has_partial_ts = re.search(r"\b\d{2}:\d{2}\b", line) is not None
            if has_partial_ts and not has_full_ts:
                continue
        m = re.search(r"(\d{2}):(\d{2}):(\d{2})", line)
        if m:
            ts = int(m.group(1)) * 3600 + int(m.group(2)) * 60 + int(m.group(3))
            if ts < min_ts or ts > max_ts:
                continue
        cleaned.append(line)
    return "\n".join(cleaned).strip()


def subdividir_bloque_ffmpeg(chunk_path: Path, sub_chunk_sec: int = 600):
    total_sec = obtener_duracion_segundos(chunk_path)
    dir_tmp = Path(tempfile.mkdtemp())
    parts = []
    start = 0
    idx = 0
    while start < total_sec:
        dur = min(sub_chunk_sec, total_sec - start)
        out = dir_tmp / f"sub_{idx:02d}.wav"
        subprocess.run(
            [
                get_bin("ffmpeg"),
                "-y",
                "-i", str(chunk_path),
                "-ss", str(start),
                "-t", str(dur),
                "-vn",
                "-ac", "1",
                "-ar", "16000",
                "-c:a", "pcm_s16le",
                str(out),
            ],
            capture_output=True,
            check=True,
        )
        parts.append((out, int(start), int(dur)))
        if start + sub_chunk_sec >= total_sec:
            break
        start += sub_chunk_sec
        idx += 1
    return dir_tmp, parts


def generar_texto_api(model, gcs_uri: str, mime_type: str, prompt: str) -> str:
    """Llama a la API con retry exponencial en caso de 429."""
    generate_kwargs = {
        "contents": [prompt, Part.from_uri(uri=gcs_uri, mime_type=mime_type)],
        "generation_config": GenerationConfig(
            temperature=0.0,
            candidate_count=1,
            max_output_tokens=MAX_OUTPUT_TOKENS,
        ),
        "stream": True,
    }
    if ThinkingConfig is not None:
        generate_kwargs["thinking_config"] = ThinkingConfig(thinking_budget=1024)

    for attempt in range(1, MAX_RETRIES_429 + 1):
        try:
            stream = model.generate_content(**generate_kwargs)
            chunks = []
            for chunk in stream:
                part_text = ""
                try:
                    part_text = getattr(chunk, "text", None) or ""
                except Exception:
                    part_text = ""
                if not part_text:
                    part_text = extract_text_from_chunk(chunk)
                if part_text:
                    chunks.append(part_text)
            return "".join(chunks).strip()
        except Exception as e:
            err_str = str(e)
            is_429 = "429" in err_str or "RESOURCE_EXHAUSTED" in err_str or "Resource exhausted" in err_str
            if is_429 and attempt < MAX_RETRIES_429:
                wait = BACKOFF_BASE_SECONDS * (2 ** (attempt - 1))  # 60, 120, 240, 480...
                time.sleep(wait)
            else:
                raise

    return ""


def format_hhmmss(total_seconds: float) -> str:
    secs = max(0, int(total_seconds))
    h = secs // 3600
    m = (secs % 3600) // 60
    s = secs % 60
    return f"{h:02d}:{m:02d}:{s:02d}"


def get_bin(name: str) -> str:
    if hasattr(sys, "frozen"):
        base = Path(getattr(sys, "_MEIPASS", Path(os.path.dirname(sys.executable))))
        candidate = base / f"{name}.exe"
        if candidate.exists():
            return str(candidate)
    local_candidate = Path(__file__).parent / f"{name}.exe"
    if local_candidate.exists():
        return str(local_candidate)
    return name


def obtener_duracion_segundos(path: Path) -> float:
    result = subprocess.run(
        [
            get_bin("ffprobe"),
            "-v", "error",
            "-show_entries", "format=duration",
            "-of", "default=noprint_wrappers=1:nokey=1",
            str(path),
        ],
        capture_output=True,
        text=True,
        check=True,
    )
    return float(result.stdout.strip())


def cortar_audio_ffmpeg(path: Path, chunk_min: int, solape_seg: int):
    total_sec = obtener_duracion_segundos(path)
    bloque_seg = chunk_min * 60
    dir_tmp = Path(tempfile.mkdtemp())
    fragmentos = []
    inicio = 0
    idx = 0
    while inicio < total_sec:
        duracion = min(bloque_seg, total_sec - inicio)
        tmp_path = dir_tmp / f"chunk_{idx:03d}.wav"
        subprocess.run(
            [
                get_bin("ffmpeg"),
                "-y",
                "-i", str(path),
                "-ss", str(inicio),
                "-t", str(duracion),
                "-vn",
                "-ac", "1",
                "-ar", "16000",
                "-c:a", "pcm_s16le",
                str(tmp_path),
            ],
            capture_output=True,
            check=True,
        )
        fragmentos.append((tmp_path, int(inicio), int(duracion)))
        if inicio + bloque_seg >= total_sec:
            break
        inicio += max(1, bloque_seg - solape_seg)
        idx += 1
    return dir_tmp, fragmentos

def unir_textos_bloques(textos_bloques: list, solape_seg: int, chunk_min: int) -> str:
    if not textos_bloques:
        return ""
    if len(textos_bloques) == 1:
        return textos_bloques[0]
        
    lineas_unidas = []
    ultimo_ts_global = -1
    ultima_linea_texto = ""
    
    for idx, text in enumerate(textos_bloques):
        for raw in text.splitlines():
            line = raw.strip()
            if not line:
                continue
                
            m = re.search(r"(\d{2}):(\d{2}):(\d{2})", line)
            ts_actual = ultimo_ts_global 
            
            if m:
                ts_actual = int(m.group(1)) * 3600 + int(m.group(2)) * 60 + int(m.group(3))
                
          
            if ts_actual > ultimo_ts_global:
                lineas_unidas.append(line)
                ultimo_ts_global = ts_actual
                ultima_linea_texto = line
            elif ts_actual == ultimo_ts_global and line != ultima_linea_texto:
                lineas_unidas.append(line)
                ultima_linea_texto = line
                
    return "\n".join(lineas_unidas)



def guardar_word(texto: str, ruta_salida: Path, nombre_audio: str) -> None:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(12)
    style.font.bold = False

    doc.add_paragraph(f"Archivo: {nombre_audio}")
    doc.add_paragraph(f"Fecha de transcripción: {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    doc.add_paragraph("")

    for linea in texto.splitlines():
        linea = linea.strip()
        if not linea:
            doc.add_paragraph()
            continue
        p = doc.add_paragraph()
        if linea.startswith("[") and "]" in linea:
            split_idx = linea.find("]") + 1
            head = linea[:split_idx]
            tail = linea[split_idx:].lstrip()
            run_head = p.add_run(head)
            run_head.font.color.rgb = RGBColor(0x00, 0x66, 0xCC)
            run_head.font.name = "Arial"
            run_head.font.size = Pt(12)
            run_tail = p.add_run(f" {tail}" if tail else "")
            run_tail.font.name = "Arial"
            run_tail.font.size = Pt(12)
        else:
            run = p.add_run(linea)
            run.font.name = "Arial"
            run.font.size = Pt(12)

    doc.save(str(ruta_salida))


# ══════════════════════════════════════════════════════════════════════════════
# HILO DE TRANSCRIPCIÓN
# ══════════════════════════════════════════════════════════════════════════════
class WorkerThread(QThread):
    progreso      = pyqtSignal(str)
    progreso_tick = pyqtSignal(str)
    terminado     = pyqtSignal(str)
    error         = pyqtSignal(str)

    def __init__(self, audio_path: str):
        super().__init__()
        self.audio_path = audio_path
        self._tick_stop = threading.Event()

    def _iniciar_contador(self, label: str):
        self._tick_stop.clear()
        inicio = time.time()
        def tick():
            while not self._tick_stop.is_set():
                s = int(time.time() - inicio)
                m, s = divmod(s, 60)
                self.progreso_tick.emit(f" {label} {m:02d}:{s:02d}")
                time.sleep(1)
        threading.Thread(target=tick, daemon=True).start()

    def _detener_contador(self):
        self._tick_stop.set()

    def run(self):
        ruta = Path(self.audio_path)
        dir_tmp = None

        try:
            if not ruta.exists():
                raise FileNotFoundError(f"No existe el archivo de audio: {ruta}")

            storage_client = storage.Client()
            bucket = storage_client.bucket(BUCKET_NAME)
            vertexai.init(project=PROJECT_ID, location=LOCATION)
            model = GenerativeModel(MODEL_NAME)
            
            self.progreso.emit(" Cortando el audio principal. Por favor espera ...")
            dir_tmp, fragmentos = cortar_audio_ffmpeg(ruta, MINUTOS_BLOQUE, SEGUNDOS_SOLAPAR)
            self.progreso.emit(f"Audio listo: dividido en {len(fragmentos)} fragmentos.")

            textos = []
            cola_anterior = ""
            for idx, (ruta_frag, inicio_seg, duracion_seg) in enumerate(fragmentos, 1):
                blob = None
                try:
                    ext = ruta_frag.suffix.lower()
                    mime_type = MIME_TYPES.get(ext, "audio/mpeg")
                    blob_name = f"{GCS_UPLOAD_PREFIX}{int(time.time())}_chunk_{idx:03d}{ext}"
                    blob = bucket.blob(blob_name)

                    self.progreso.emit(f"Subiendo fragmento {idx}/{len(fragmentos)}...")
                    self._iniciar_contador(f"Subiendo {idx}/{len(fragmentos)}")
                    blob.upload_from_filename(str(ruta_frag))
                    self._detener_contador()

                    gcs_uri = f"gs://{BUCKET_NAME}/{blob_name}"
                    prompt = crear_prompt_bloque(inicio_seg, duracion_seg, cola_anterior, strict=False)

                    self.progreso.emit(f"Transcribiendo fragmento {idx}/{len(fragmentos)}...")
                    self._iniciar_contador(f"Transcribiendo {idx}/{len(fragmentos)}")

                    if idx > 1:
                        time.sleep(API_SLEEP_SECONDS)

                    full_text = generar_texto_api(model, gcs_uri, mime_type, prompt)
                    full_text = normalizar_texto_bloque(full_text, inicio_seg, duracion_seg)

                    # Validación de cobertura temporal
                    if cobertura_bloque_sospechosa(full_text, inicio_seg, duracion_seg):
                        self.progreso.emit(f"Reintento chunk {idx}: cobertura temporal incompleta detectada.")
                        time.sleep(API_SLEEP_SECONDS)
                        strict_prompt = crear_prompt_bloque(inicio_seg, duracion_seg, "", strict=True)
                        strict_text = generar_texto_api(model, gcs_uri, mime_type, strict_prompt)
                        if strict_text:
                            full_text = normalizar_texto_bloque(strict_text, inicio_seg, duracion_seg)

                    # Segundo intento
                    if cobertura_bloque_sospechosa(full_text, inicio_seg, duracion_seg):
                        self.progreso.emit(f"Segundo reintento chunk {idx}: sigue saltando minutos del rango.")
                        time.sleep(API_SLEEP_SECONDS)
                        strict_prompt_2 = (
                            crear_prompt_bloque(inicio_seg, duracion_seg, "", strict=True)
                            + "\n\nNO empieces en minuto intermedio. Debes cubrir desde el inicio hasta el final del rango."
                        )
                        strict_text_2 = generar_texto_api(model, gcs_uri, mime_type, strict_prompt_2)
                        if strict_text_2:
                            full_text = normalizar_texto_bloque(strict_text_2, inicio_seg, duracion_seg)

                    # Subdivisión si no deja de perderse información
                    if cobertura_bloque_sospechosa(full_text, inicio_seg, duracion_seg):
                        self.progreso.emit(f"CHUNK_{idx} ERROR COBERTURA: Iniciando subdivisión de bloque.")
                        sub_tmpdir = None
                        try:
                            sub_tmpdir, sub_parts = subdividir_bloque_ffmpeg(ruta_frag, sub_chunk_sec=600)
                            rescued = []
                            for s_idx, (sub_path, sub_rel_start, sub_dur) in enumerate(sub_parts, 1):
                                sub_blob = None
                                try:
                                    time.sleep(API_SLEEP_SECONDS)
                                    sub_blob_name = f"{GCS_UPLOAD_PREFIX}{int(time.time())}_chunk_{idx:03d}_sub_{s_idx:02d}.wav"
                                    sub_blob = bucket.blob(sub_blob_name)
                                    sub_blob.upload_from_filename(str(sub_path))
                                    sub_uri = f"gs://{BUCKET_NAME}/{sub_blob_name}"
                                    sub_offset_abs = inicio_seg + sub_rel_start
                                    sub_prompt = crear_prompt_bloque(sub_offset_abs, sub_dur, "", strict=True)
                                    sub_text = generar_texto_api(model, sub_uri, "audio/wav", sub_prompt)
                                    sub_text = normalizar_texto_bloque(sub_text, sub_offset_abs, sub_dur)
                                    if sub_text:
                                        rescued.append(sub_text)
                                finally:
                                    try:
                                        if sub_blob is not None:
                                            sub_blob.delete()
                                    except Exception:
                                        pass
                            if rescued:
                                full_text = "\n".join(rescued).strip()

                            # Segundo nivel de subdivisión (5 min) si falla el primero
                            if cobertura_bloque_sospechosa(full_text, inicio_seg, duracion_seg):
                                self.progreso.emit(f"CHUNK_{idx} FATAL: Iniciando deep level parse (5m).")
                                rescued2 = []
                                sub_tmpdir2, sub_parts2 = subdividir_bloque_ffmpeg(ruta_frag, sub_chunk_sec=300)
                                try:
                                    for s_idx2, (sub_path2, sub_rel_start2, sub_dur2) in enumerate(sub_parts2, 1):
                                        sub_blob2 = None
                                        try:
                                            time.sleep(API_SLEEP_SECONDS)
                                            sub_blob_name2 = f"{GCS_UPLOAD_PREFIX}{int(time.time())}_chunk_{idx:03d}_deep_{s_idx2:02d}.wav"
                                            sub_blob2 = bucket.blob(sub_blob_name2)
                                            sub_blob2.upload_from_filename(str(sub_path2))
                                            sub_uri2 = f"gs://{BUCKET_NAME}/{sub_blob_name2}"
                                            sub_offset_abs2 = inicio_seg + sub_rel_start2
                                            sub_prompt2 = crear_prompt_bloque(sub_offset_abs2, sub_dur2, "", strict=True)
                                            sub_text2 = generar_texto_api(model, sub_uri2, "audio/wav", sub_prompt2)
                                            sub_text2 = normalizar_texto_bloque(sub_text2, sub_offset_abs2, sub_dur2)
                                            if sub_text2:
                                                rescued2.append(sub_text2)
                                        finally:
                                            try:
                                                if sub_blob2 is not None:
                                                    sub_blob2.delete()
                                            except Exception:
                                                pass
                                finally:
                                    try:
                                        for ch2 in sub_tmpdir2.glob("*"):
                                            ch2.unlink(missing_ok=True)
                                        sub_tmpdir2.rmdir()
                                    except Exception:
                                        pass
                                if rescued2:
                                    full_text = "\n".join(rescued2).strip()
                        finally:
                            if sub_tmpdir is not None:
                                try:
                                    for child in sub_tmpdir.glob("*"):
                                        child.unlink(missing_ok=True)
                                    sub_tmpdir.rmdir()
                                except Exception:
                                    pass

                    self._detener_contador()

                    if not full_text:
                        self.progreso.emit(f"Chunk {idx}: Vacío (posible silencio prolongado).")
                        full_text = f"[{format_hhmmss(inicio_seg)} - {format_hhmmss(inicio_seg + duracion_seg)} - Fragmento sin voces claras]"
                    else:
                        self.progreso.emit(f"Chunk {idx}: {len(full_text)} caracteres.")
                    
                    textos.append(full_text)
                    tail_lines = [ln for ln in full_text.splitlines() if ln.strip()]
                    cola_anterior = "\n".join(tail_lines[-12:]) if tail_lines else ""
                finally:
                    self._detener_contador()
                    try:
                        if blob is not None:
                            blob.delete()
                    except Exception:
                        pass
                    try:
                        ruta_frag.unlink(missing_ok=True)
                    except Exception:
                        pass

            texto = unir_textos_bloques(textos, SEGUNDOS_SOLAPAR, MINUTOS_BLOQUE).strip()
            if not texto:
                raise RuntimeError("Sin salida de texto. Comprueba el archivo de audio.")

            self.progreso.emit(" Generando documento Word...")
            salida = ruta.parent / (ruta.stem + "_transcripcion.docx")
            guardar_word(texto, salida, ruta.name)
            self.terminado.emit(str(salida))

        except Exception as e:
            self._detener_contador()
            self.error.emit(str(e))
        finally:
            self._detener_contador()
            if dir_tmp is not None:
                try:
                    for child in dir_tmp.glob("*"):
                        child.unlink(missing_ok=True)
                    dir_tmp.rmdir()
                except Exception:
                    pass


# ══════════════════════════════════════════════════════════════════════════════
# INTERFAZ GRÁFICA
# ══════════════════════════════════════════════════════════════════════════════
class TranscriptorApp(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Transcripción SocioGraph")
        from PyQt5.QtGui import QIcon
        self.setWindowIcon(QIcon("icono.ico"))
        self.setMinimumWidth(520)
        self.audio_path = None
        self.worker     = None
        self._build_ui()

    def _build_ui(self):
        root = QVBoxLayout()
        root.setSpacing(12)
        root.setContentsMargins(20, 20, 20, 20)
        self.setLayout(root)

        grp_cfg = QGroupBox("Configuración Vertex AI")
        lay_cfg = QVBoxLayout()
        lay_cfg.addWidget(QLabel(f"Proyecto: {PROJECT_ID}"))
        lay_cfg.addWidget(QLabel(f"Bucket: {BUCKET_NAME}"))
        grp_cfg.setLayout(lay_cfg)
        root.addWidget(grp_cfg)

        grp_file = QGroupBox("Archivo de audio")
        lay_file = QVBoxLayout()
        btn_file = QPushButton("  Seleccionar archivo de audio…")
        btn_file.clicked.connect(self._elegir_archivo)
        self.lbl_file = QLabel("Ningún archivo seleccionado")
        self.lbl_file.setStyleSheet("color: gray; font-size: 10px;")
        lay_file.addWidget(btn_file)
        lay_file.addWidget(self.lbl_file)
        grp_file.setLayout(lay_file)
        root.addWidget(grp_file)

        self.btn_go = QPushButton("▶Generar transcripción")
        self.btn_go.setEnabled(False)
        self.btn_go.setFixedHeight(40)
        self.btn_go.setFont(QFont("Arial", 11, QFont.Bold))
        self.btn_go.clicked.connect(self._transcribir)
        root.addWidget(self.btn_go)

        self.progress = QProgressBar()
        self.progress.setRange(0, 0)
        self.progress.setVisible(False)
        root.addWidget(self.progress)

        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setFixedHeight(110)
        self.log.setFont(QFont("Courier New", 9))
        root.addWidget(self.log)

    def _elegir_archivo(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Selecciona audio", "",
            "Audio (*.mp3 *.wav *.m4a *.aac *.flac *.ogg)"
        )
        if path:
            self.audio_path = path
            self.lbl_file.setText(Path(path).name)
            self.lbl_file.setStyleSheet("color: black; font-size: 10px;")
            self.btn_go.setEnabled(True)

    def _log(self, msg: str):
        self.log.append(msg)

    def _log_tick(self, msg: str):

        cursor = self.log.textCursor()
        cursor.movePosition(cursor.End)
        cursor.select(cursor.LineUnderCursor)
        last_line = cursor.selectedText()
        # Solo sobreescribe si la última línea es un medidor de tiempo nuestro (ej. " Subiendo...", " Transcribiendo...")
        if last_line.startswith(" Subiendo") or last_line.startswith(" Transcribiendo"):
            cursor.removeSelectedText()
            cursor.deletePreviousChar()
            self.log.setTextCursor(cursor)
        self.log.append(msg)

    def _transcribir(self):
        self.btn_go.setEnabled(False)
        self.progress.setVisible(True)
        self.log.clear()

        self.worker = WorkerThread(self.audio_path)
        self.worker.progreso.connect(self._log)
        self.worker.progreso_tick.connect(self._log_tick)
        self.worker.terminado.connect(self._on_ok)
        self.worker.error.connect(self._on_error)
        self.worker.start()

    def _on_ok(self, ruta: str):
        self.progress.setVisible(False)
        self.btn_go.setEnabled(True)
        self._log(f" Documento guardado en:\n   {ruta}")
        QMessageBox.information(self, "Transcripción completada",
                                f"Archivo guardado en:\n{ruta}")

    def _on_error(self, msg: str):
        self.progress.setVisible(False)
        self.btn_go.setEnabled(True)
        self._log(f"Error: {msg}")
        QMessageBox.critical(self, "Error en la transcripción", msg)


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = TranscriptorApp()
    window.show()
    sys.exit(app.exec_())