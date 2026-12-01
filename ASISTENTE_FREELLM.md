# Asistente FreeLLMApi

## Configuración

Variables de entorno (nunca en el repositorio):

```bash
export FREELLM_BASE_URL="https://tu-instancia/v1"
export FREELLM_API_KEY="..."      # opcional si la instancia no exige clave
export FREELLM_MODEL="nombre-modelo"
```

Si `FREELLM_BASE_URL` termina en `/v1`, se usa
`{BASE}/chat/completions`; si no, se añade `/v1/chat/completions`.
El contrato es el de OpenAI.

## Arquitectura

```
Streamlit (sidebar)
   └── asistente_freellm.preguntar(pregunta, contexto)
          └── POST /v1/chat/completions
                 └── FreeLLMApi
```

- El contexto se construye con el estado de la última ejecución (carpeta,
  fase y resumen). No se envían los Excel completos.
- La llamada solo ocurre al pulsar **Preguntar**.
- Si faltan variables, la UI muestra instrucciones y no llama a la red.
- Para producción se recomienda poner las variables en
  `.streamlit/secrets.toml` y leerlas con `st.secrets`, no en el código.

## Casos de uso

- Explicar ZOOM, Rango 1/2, PREVISIONES o GAP.
- Resumir el resultado de una ejecución.
- Responder dudas sobre columnas y fuentes.

## Límites

No se ha fijado una URL concreta: el usuario debe configurarla. El asistente no
sustituye las validaciones del pipeline; solo explica y resume.
