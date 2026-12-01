#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Cliente mínimo para una instancia FreeLLMApi compatible con OpenAI."""

import os

import requests

BASE = os.getenv("FREELLM_BASE_URL", "").rstrip("/")
KEY = os.getenv("FREELLM_API_KEY", "")
MODEL = os.getenv("FREELLM_MODEL", "default")


def disponible() -> bool:
    return bool(BASE)


def _url():
    if BASE.endswith("/v1"):
        return BASE + "/chat/completions"
    return BASE + "/v1/chat/completions"


def preguntar(pregunta: str, contexto: str = "", timeout: int = 60) -> str:
    if not BASE:
        return ("Configura FREELLM_BASE_URL (y opcionalmente FREELLM_API_KEY/"
                "FREELLM_MODEL) para activar el asistente.")
    mensajes = [
        {"role": "system", "content":
         "Eres un asistente experto en los informes SEMI. Responde en español, "
         "breve y claro. Usa el contexto proporcionado; si falta un dato, dilo."},
        {"role": "user", "content": f"Contexto:\n{contexto}\n\nPregunta: {pregunta}"},
    ]
    headers = {"Content-Type": "application/json"}
    if KEY:
        headers["Authorization"] = f"Bearer {KEY}"
    payload = {"model": MODEL, "messages": mensajes, "temperature": 0.2}
    try:
        r = requests.post(_url(), json=payload, headers=headers, timeout=timeout)
        r.raise_for_status()
        data = r.json()
        return data["choices"][0]["message"]["content"].strip()
    except Exception as e:  # noqa: BLE001
        return f"No se pudo consultar FreeLLMApi: {e}"
