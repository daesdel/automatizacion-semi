# Frontend SEMI

## Diseño

- Tema claro con acento teal (`#0F766E`), definido en `.streamlit/config.toml`.
- Cabecera tipo *hero* con gradiente y chips de estado.
- Contenedores y métricas con bordes suaves y sombra ligera.
- Barra lateral con asistente FreeLLMApi.

## Ejecución

- **Ejecutar Todo**: Pipeline + Fases 6, 7, 8 y 9.
- Botones individuales para Fases 1, 2, 5, 6, 7, 8 y 9.
- Campos de ruta y exploradores de archivos (`st.file_uploader`) para las
  Fases 8 y 9.
- Barra, cronómetro, consola y botón de parada en cada ejecución.

## Asistente

Ver [ASISTENTE_FREELLM.md](ASISTENTE_FREELLM.md). Se activa con
`FREELLM_BASE_URL` y opcionalmente `FREELLM_API_KEY` y `FREELLM_MODEL`.

## Arranque

```bash
python3 -m streamlit run automatizacion/app_streamlit.py
```
