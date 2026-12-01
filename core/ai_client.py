"""Прямой запрос к AI-модели. Провайдер выбирается настройкой `ai_provider`:

- `ask` — Ask API (`POST https://ask.oryxml.com/v1/ask`, ответ потоком SSE, файлы: PDF,
  картинки и текст);
- `deepseek` — OpenAI-совместимый `POST {ai_base_url}/chat/completions` (адрес, модель и
  уровень thinking — `ai_base_url`/`ai_model`/`ai_reasoning`; конфиг взят из Cline CLI).

Используется только если включено «Использовать AI» в настройках и есть ключ: сначала
переменная окружения провайдера (`ASK_API_KEY` или `DEEPSEEK_API_KEY`), затем машинные
настройки (`ai_api_key` / `deepseek_api_key` в `%APPDATA%/workai/state.json`, `core/config.py`).
Только стандартная библиотека. Документы уходят на внешний сервер: включать осознанно.
"""
from __future__ import annotations

import base64
import json
import mimetypes
import os
import time
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any

BASE_URL = "https://ask.oryxml.com"
DEFAULT_MODEL = "claude-sonnet-5-5"
MAX_PDF_B64 = 10_000_000  # лимит API на PDF (символов base64)

# Провайдеры: `ask` — Ask API, `deepseek` — OpenAI-совместимый `/chat/completions`.
PROVIDER_ASK = "ask"
PROVIDER_DEEPSEEK = "deepseek"
PROVIDERS = (PROVIDER_ASK, PROVIDER_DEEPSEEK)
PROVIDER_ALIASES = {"openai": PROVIDER_DEEPSEEK, "openai-compatible": PROVIDER_DEEPSEEK}
DEEPSEEK_BASE_URL = "https://api.deepseek.com/v1"
# Модель по умолчанию для DeepSeek: `api.deepseek.com` принимает `deepseek-flash` и
# `deepseek-v4-pro` (проверено 01.12); `deepseek-v4.1-flash-1017` — имя из каталога
# шлюза Cline, прямой API его не знает (`400 invalid_request_error`).
DEEPSEEK_DEFAULT_MODEL = "deepseek-v4-pro"
KEY_ENV = {PROVIDER_ASK: "ASK_API_KEY", PROVIDER_DEEPSEEK: "DEEPSEEK_API_KEY"}
KEY_SETTING = {PROVIDER_ASK: "ai_api_key", PROVIDER_DEEPSEEK: "deepseek_api_key"}


class AIError(RuntimeError):
    """Ошибка обращения к модели (сеть, лимит, неверный ключ, пустой ответ)."""

    def __init__(self, message: str, code: str = "", retry_after: float | None = None):
        super().__init__(message)
        self.code = code
        self.retry_after = retry_after


def provider(settings: dict[str, Any] | None = None) -> str:
    """Провайдер из настроек: `ask` (по умолчанию) или `deepseek` (`openai` — синоним)."""
    name = str((settings or {}).get("ai_provider") or PROVIDER_ASK).strip().lower()
    name = PROVIDER_ALIASES.get(name, name)
    return name if name in PROVIDERS else PROVIDER_ASK


def base_url(settings: dict[str, Any] | None = None) -> str:
    """Базовый адрес провайдера: у DeepSeek — `ai_base_url` или `api.deepseek.com`."""
    if provider(settings) == PROVIDER_DEEPSEEK:
        return str((settings or {}).get("ai_base_url") or DEEPSEEK_BASE_URL).rstrip("/")
    return BASE_URL


def get_model(settings: dict[str, Any] | None = None) -> str:
    """Модель из `ai_model` или умолчание провайдера."""
    model = str((settings or {}).get("ai_model") or "").strip()
    if model:
        return model
    return DEEPSEEK_DEFAULT_MODEL if provider(settings) == PROVIDER_DEEPSEEK else DEFAULT_MODEL


def get_key(settings: dict[str, Any] | None = None) -> str:
    """Ключ провайдера: переменная окружения главнее машинного слоя настроек."""
    name = provider(settings)
    return (os.environ.get(KEY_ENV[name]) or (settings or {}).get(KEY_SETTING[name]) or "").strip()


def is_enabled(settings: dict[str, Any] | None) -> bool:
    """AI включён флажком и ключ задан."""
    return bool(settings and settings.get("use_ai") and get_key(settings))


def file_part(path: str | Path) -> dict[str, Any]:
    """Файл для поля `files`: картинка или PDF (base64), текст — как текст."""
    p = Path(path)
    mt = mimetypes.guess_type(p.name)[0] or ""
    raw = p.read_bytes()
    if mt.startswith("image/") or mt == "application/pdf":
        data = base64.b64encode(raw).decode("ascii")
        if mt == "application/pdf" and len(data) > MAX_PDF_B64:
            raise AIError(f"PDF слишком большой для API: {p.name}", "file_too_large")
        # вид файла для PDF в документации не назван; проверено: принимается kind="pdf"
        kind = "image" if mt.startswith("image/") else "pdf"
        return {"kind": kind, "name": p.name, "mediaType": mt, "data": data}
    return {"kind": "text", "name": p.name, "text": raw.decode("utf-8", "replace")}


def parse_sse(lines) -> tuple[str, dict[str, Any]]:
    """Разбирает строки SSE: возвращает (текст из delta, данные done). error -> AIError."""
    event, text, done, finished = "", [], {}, False
    for raw in lines:
        line = raw.decode("utf-8") if isinstance(raw, bytes) else raw
        line = line.rstrip("\r\n")
        if line.startswith("event: "):
            event = line[7:]
        elif line.startswith("data: "):
            try:
                data = json.loads(line[6:])
            except ValueError:
                continue
            if event == "delta":
                text.append(data.get("text", ""))
            elif event == "error":
                raise AIError(data.get("message", "ошибка модели"), data.get("code", ""),
                              None)
            elif event == "done":
                done, finished = data, True
    if not finished:
        raise AIError("соединение оборвалось до конца ответа", "dropped")
    return "".join(text), done


def _post(url: str, payload: bytes, headers: dict[str, str], *, timeout: float, retries: int,
          opener, reader) -> Any:
    """POST с повторами на 429/502/503/504; `reader` разбирает успешный ответ."""
    last: AIError | None = None
    for attempt in range(retries + 1):
        req = urllib.request.Request(url, data=payload, method="POST", headers=headers)
        try:
            with opener(req, timeout=timeout) as resp:
                return reader(resp)
        except urllib.error.HTTPError as e:
            try:
                err = json.loads(e.read().decode("utf-8")).get("error", {})
            except Exception:
                err = {}
            wait = e.headers.get("Retry-After") if e.headers else None
            last = AIError(err.get("message") or f"HTTP {e.code}", err.get("code", str(e.code)),
                           float(wait) if wait and wait.isdigit() else None)
            if e.code not in (429, 502, 503, 504) or attempt == retries:
                raise last
        except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
            last = AIError(f"нет связи с сервером: {e}", "network")
            if attempt == retries:
                raise last
        time.sleep(min(last.retry_after or 5.0, 30.0) if last else 5.0)
    raise last or AIError("неизвестная ошибка")


def ask_api(prompt: str, *, settings: dict[str, Any] | None = None, system: str = "",
            files: list[dict[str, Any]] | None = None, model: str = "", timeout: float = 240.0,
            retries: int = 2, opener=urllib.request.urlopen) -> str:
    """Ask API (`POST /v1/ask`, ответ потоком SSE), возвращает текст ответа целиком."""
    key = get_key(settings)
    if not key:
        raise AIError("не задан ASK_API_KEY", "no_key")
    body: dict[str, Any] = {"prompt": prompt, "model": model or get_model(settings)}
    if system:
        body["system"] = system
    if files:
        body["files"] = files
    headers = {"Authorization": f"Bearer {key}", "Content-Type": "application/json",
               "Idempotency-Key": f"workai-{time.time_ns()}"}
    return _post(BASE_URL + "/v1/ask", json.dumps(body).encode("utf-8"), headers,
                 timeout=timeout, retries=retries, opener=opener,
                 reader=lambda resp: parse_sse(resp)[0])


def chat_completion(prompt: str, *, settings: dict[str, Any] | None = None, system: str = "",
                    files: list[dict[str, Any]] | None = None, model: str = "",
                    timeout: float = 240.0, retries: int = 2,
                    opener=urllib.request.urlopen) -> str:
    """OpenAI-совместимый `/chat/completions` (DeepSeek): текст и картинки data-URL."""
    key = get_key(settings)
    if not key:
        raise AIError("не задан ключ DeepSeek (DEEPSEEK_API_KEY или deepseek_api_key)", "no_key")
    text, images = _openai_content(prompt, files)
    messages: list[dict[str, Any]] = []
    if system:
        messages.append({"role": "system", "content": system})
    if images:
        messages.append({"role": "user", "content": [{"type": "text", "text": text}, *images]})
    else:
        messages.append({"role": "user", "content": text})
    body: dict[str, Any] = {"model": model or get_model(settings), "messages": messages,
                            "stream": False}
    effort = str((settings or {}).get("ai_reasoning") or "").strip()
    if effort:
        body["reasoning_effort"] = effort
    headers = {"Authorization": f"Bearer {key}", "Content-Type": "application/json"}
    return _post(base_url(settings) + "/chat/completions", json.dumps(body).encode("utf-8"),
                 headers, timeout=timeout, retries=retries, opener=opener, reader=_read_chat)


def _openai_content(prompt: str, files: list[dict[str, Any]] | None) -> tuple[str, list[dict[str, Any]]]:
    """Текст запроса и картинки (data-URL); PDF и прочие файлы провайдер не принимает."""
    text = prompt
    images: list[dict[str, Any]] = []
    for part in files or []:
        kind = str(part.get("kind") or "")
        if kind == "text":
            text = (text + "\n\n" + str(part.get("text") or "")).strip()
        elif kind == "image":
            media = part.get("mediaType") or "image/png"
            images.append({"type": "image_url",
                           "image_url": {"url": f"data:{media};base64,{part.get('data')}"}})
        else:
            raise AIError(f"провайдер не принимает файлы: {part.get('name') or kind or 'файл'}",
                          "file_not_supported")
    return text, images


def _read_chat(resp) -> str:
    """Ответ `/chat/completions`: текст первого варианта."""
    raw = resp.read()
    text = raw.decode("utf-8") if isinstance(raw, bytes) else raw
    try:
        data = json.loads(text)
    except ValueError:
        raise AIError("ответ не JSON: " + text[:120], "bad_format")
    choices = data.get("choices") or []
    answer = ((choices[0] or {}).get("message") or {}).get("content") if choices else ""
    if not answer:
        raise AIError("пустой ответ модели", "empty")
    return answer


def ask(prompt: str, *, settings: dict[str, Any] | None = None, system: str = "",
        files: list[dict[str, Any]] | None = None, model: str = "", timeout: float = 240.0,
        retries: int = 2, opener=urllib.request.urlopen) -> str:
    """Один вопрос к модели; провайдер выбирается настройкой `ai_provider`."""
    target = chat_completion if provider(settings) == PROVIDER_DEEPSEEK else ask_api
    return target(prompt, settings=settings, system=system, files=files, model=model,
                  timeout=timeout, retries=retries, opener=opener)



def strip_fences(text: str) -> str:
    """Убирает ```-обёртку, если модель всё же её добавила."""
    t = text.strip()
    if t.startswith("```"):
        t = t.split("\n", 1)[1] if "\n" in t else ""
        if t.rstrip().endswith("```"):
            t = t.rstrip()[:-3]
    return t.strip()

