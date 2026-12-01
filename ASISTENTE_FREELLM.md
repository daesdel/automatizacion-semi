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
- La llamada solo ocurre al enviar el chat con **Enter** (`st.chat_input`).
- Si faltan variables, la UI muestra instrucciones y no llama a la red.
- Para producción se recomienda poner las variables en
  `.streamlit/secrets.toml` y leerlas con `st.secrets`, no en el código.

## Autenticación con Pangolin

Pangolin inyecta estas cabeceras cuando conoce al usuario:

| Cabecera | Contenido |
|---|---|
| `Remote-User` | usuario o ID |
| `Remote-Email` | email |
| `Remote-Name` | nombre completo |
| `Remote-Role` | rol/grupo |

La app las lee con `st.context.headers` y normaliza los nombres a minúsculas.
La primera que encuentre activa el asistente y se guarda en
`st.session_state.pangolin_user`.

Variables:

```bash
export PANGOLIN_LOGIN_URL="https://tu-dominio/oauth"
export PANGOLIN_AUTH="auto"   # auto | on | off
```

- `auto`: activa el asistente si llega alguna cabecera `Remote-*` o
  `X-Pangolin-*`.
- `on`: exige cabecera siempre.
- `off`: solo para desarrollo local, sin proxy.

Si no hay cabecera, la app funciona normalmente pero el asistente muestra
**Inicia sesión para usar el asistente** y un botón a `PANGOLIN_LOGIN_URL`.

### Comprobar la cabecera

Detrás de Pangolin:

```bash
curl -s -H "Remote-User: prueba" http://127.0.0.1:8501/_stcore/health
```

En la app, el estado aparece en la barra lateral. Si Pangolin no envía
`Remote-*`, revisa que el recurso tenga autenticación SSO/OTP (los métodos PIN o
password no aportan identidad) y que el proxy no elimine las cabeceras.

Documentación oficial:
[Forwarded Headers](https://docs.pangolin.net/manage/access-control/forwarded-headers).

## Casos de uso

- Explicar ZOOM, Rango 1/2, PREVISIONES o GAP.
- Resumir el resultado de una ejecución.
- Responder dudas sobre columnas y fuentes.

## Límites

No se ha fijado una URL concreta: el usuario debe configurarla. El asistente no
sustituye las validaciones del pipeline; solo explica y resume.
