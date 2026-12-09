# Transcripcion — Transcriptor Automático de Vídeo/Audio a Word

Aplicación de escritorio en Python con IA para transcribir vídeos y audios automáticamente y exportar documentos Word (`.docx`) listos para análisis.

> **Categoría:** Inteligencia Artificial · Procesamiento de Audio/Vídeo  
> **Stack principal:** Python 3 · Modelos de Transcripción IA · python-docx · PyInstaller  
> **Autor:** Daniel San Miguel López  
> **Portfolio:** https://danielsanmiguel.vercel.app

---

## 1. Funcionalidades principales

1. **Transcripción automatizada y exportación a Word:**
   - Motor principal `TranscripcionMA/transcripcion.py` con selector/listado de modelos (`list_models.py`) y generación de salidas en `.docx`.
2. **Manuales y empaquetado profesional:**
   - Documentación completa en `TranscripcionMA/DOCU/` (instalación, uso y memoria de prácticas) y recetas PyInstaller.

---

## 2. Arquitectura del repositorio

```text
Transcripcion/
├── .gitignore
├── TranscripcionMA/BACKUP_13_04.py
├── TranscripcionMA/DOCU/Transcriptor_Documentacion_Practicas.docx
├── TranscripcionMA/DOCU/Transcriptor_Manual_Instalacion.docx
├── TranscripcionMA/DOCU/Transcriptor_Manual_Uso.docx
├── TranscripcionMA/Transcripcion_SG.spec
├── TranscripcionMA/Transcripción_SG.spec
├── TranscripcionMA/list_models.py
├── TranscripcionMA/requirements.txt
├── TranscripcionMA/scratch.py
├── TranscripcionMA/transcripcion.py
├── TranscripcionMA/transcripcion.spec
├── TranscripcionMA/videos partidos/G12_WS_1_transcripcion.docx
├── TranscripcionMA/videos partidos/G12_WS_2_transcripcion.docx
├── TranscripcionMA/videos partidos/G12_WS_3_transcripcion.docx
├── TranscripcionMA/videos partidos/G12_WS_4_transcripcion.docx
└── TranscripcionMA/videos partidos/G12_WS_5_transcripcion.docx
```

---

## 3. Puesta en marcha

```bash
# Clonar el repositorio
git clone https://github.com/Dvni9/Transcripcion.git
cd Transcripcion

# Ejecutar
cd TranscripcionMA
pip install -r requirements.txt
python transcripcion.py
```

---

## 4. Tecnologías utilizadas

| Capa | Tecnología | Uso |
|---|---|---|
| Lenguaje | Python 3 | Pipeline de transcripción |
| IA | Speech-to-Text | Reconocimiento automático de voz |
| Exportación | Word (.docx) | Informes listos para entrega |
