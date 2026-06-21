import re

with open("TranscripcionMA/transcripcion.py", "r", encoding="utf-8") as f:
    code = f.read()

replacements = {
    r"\bCHUNK_MINUTES\b": "MINUTOS_BLOQUE",
    r"\bCHUNK_OVERLAP_SECONDS\b": "SEGUNDOS_SOLAPE",
    r"\bSTART_TOLERANCE_SEC\b": "TOLERANCIA_INICIO_SEG",
    r"\bEND_TOLERANCE_SEC\b": "TOLERANCIA_FIN_SEG",
    r"\bUSE_PREVIOUS_CONTEXT\b": "USAR_CONTEXTO_PREVIO",
    
    r"\bbuild_chunk_prompt\b": "crear_prompt_bloque",
    r"\bparse_timestamps_seconds\b": "extraer_tiempos_segundos",
    r"\bhas_repetition_loop\b": "tiene_bucle_repeticion",
    r"\bchunk_coverage_is_suspicious\b": "cobertura_bloque_sospechosa",
    r"\bnormalize_chunk_text\b": "normalizar_texto_bloque",
    r"\bsplit_single_chunk_ffmpeg\b": "subdividir_bloque_ffmpeg",
    r"\bgenerate_text_for_uri\b": "generar_texto_api",
    r"\bsplit_audio_ffmpeg\b": "cortar_audio_ffmpeg",
    r"\bmerge_chunk_texts\b": "unir_textos_bloques",
    r"\bget_duration_seconds\b": "obtener_duracion_segundos",
    r"\boffset_seg\b": "inicio_seg",
    r"\bduration_seg\b": "duracion_seg",
    r"\bchunk_sec\b": "bloque_seg",
    r"\boverlap_sec\b": "solape_seg",
    r"\bstep_sec\b": "salto_seg",
    r"\bcutoff_time\b": "tiempo_corte",
    r"\bstart_cutoff\b": "corte_inicio",
    r"\bprevious_tail\b": "cola_anterior",
    r"\bglobal_last_ts\b": "ultimo_ts_global",
    r"\bcurrent_ts\b": "ts_actual",
    r"\bmerged_lines\b": "lineas_unidas",
    r"\bchunk_texts\b": "textos_bloques",
    r"\btmpdir\b": "dir_tmp",
    r"\bfrag_path\b": "ruta_frag",
    r"\bmime_type\b": "tipo_mime",
}

for k, v in replacements.items():
    code = re.sub(k, v, code)

with open("TranscripcionMA/transcripcion.py", "w", encoding="utf-8") as f:
    f.write(code)

print("Translation done.")
