"""Optional BYOK AI helper.  Core Gridsmith never imports or calls this module."""
from __future__ import annotations

import base64
import ctypes
import json
import os
import re
import sys
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Optional


PROVIDERS = {
    "Gemini": {
        "base_url": "https://generativelanguage.googleapis.com/v1beta/openai/",
        "model": "gemini-2.5-flash",
    },
    "Groq": {
        "base_url": "https://api.groq.com/openai/v1",
        "model": "qwen/qwen3.8-27b",
    },
    "OpenRouter": {
        "base_url": "https://openrouter.ai/api/v1",
        "model": "openai/gpt-4o-mini",
    },
    "OpenAI": {
        "base_url": "https://api.openai.com/v1",
        "model": "gpt-4o-mini",
    },
    "Custom / OpenAI-compatible": {
        "base_url": "http://localhost:11434/v1",
        "model": "llama3.2",
    },
}

CONFIG_FILENAME = "config.json"


def _default_config_path() -> Path:
    base = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
    try:
        base.mkdir(parents=True, exist_ok=True)
        probe = base / ".write-test"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink(missing_ok=True)
        return base / CONFIG_FILENAME
    except Exception:
        fallback = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "GridsmithStudio"
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback / CONFIG_FILENAME


@dataclass
class AIConfig:
    enabled: bool = False
    provider: str = "Gemini"
    base_url: str = ""
    model: str = ""
    api_key_protected: str = ""
    timeout_seconds: int = 60
    max_tokens: int = 2048
    temperature: float = 0.2

    def effective_base_url(self) -> str:
        if self.base_url.strip():
            return self.base_url.strip()
        return PROVIDERS.get(self.provider, {}).get("base_url", "")

    def __post_init__(self) -> None:
        try:
            self.timeout_seconds = max(5, min(300, int(self.timeout_seconds)))
        except Exception:
            self.timeout_seconds = 60
        try:
            self.max_tokens = max(64, min(8192, int(self.max_tokens)))
        except Exception:
            self.max_tokens = 2048
        try:
            self.temperature = max(0.0, min(2.0, float(self.temperature)))
        except Exception:
            self.temperature = 0.2
        if self.provider == "Groq" and self.model.strip() in (
            "llama-3.3-70b-versatile", "llama3-70b-8192", "llama-3.1-70b-versatile",
        ):
            self.model = "qwen/qwen3.8-27b"

    def effective_model(self) -> str:
        if self.model.strip():
            return self.model.strip()
        return PROVIDERS.get(self.provider, {}).get("model", "")


class AIPluginError(Exception):
    pass


def _protect(data: str) -> str:
    """Encrypt with Windows DPAPI so a copied config.json cannot reveal the key."""
    if not data:
        return ""
    if sys.platform == "win32":
        try:
            class DATA_BLOB(ctypes.Structure):
                _fields_ = [("cbData", ctypes.c_uint32), ("pbData", ctypes.POINTER(ctypes.c_char))]
            raw = data.encode("utf-8")
            blob_in = DATA_BLOB(len(raw), ctypes.cast(ctypes.create_string_buffer(raw), ctypes.POINTER(ctypes.c_char)))
            blob_out = DATA_BLOB()
            if ctypes.windll.crypt32.CryptProtectData(ctypes.byref(blob_in), None, None, None, None, 0, ctypes.byref(blob_out)):
                try:
                    encrypted = ctypes.string_at(blob_out.pbData, blob_out.cbData)
                finally:
                    ctypes.windll.kernel32.LocalFree(blob_out.pbData)
                return "dpapi:" + base64.b64encode(encrypted).decode("ascii")
        except Exception:
            pass
    return "b64:" + base64.b64encode(data.encode("utf-8")).decode("ascii")


def _unprotect(token: str) -> str:
    if not token:
        return ""
    if token.startswith("dpapi:") and sys.platform == "win32":
        try:
            class DATA_BLOB(ctypes.Structure):
                _fields_ = [("cbData", ctypes.c_uint32), ("pbData", ctypes.POINTER(ctypes.c_char))]
            raw = base64.b64decode(token[6:])
            blob_in = DATA_BLOB(len(raw), ctypes.cast(ctypes.create_string_buffer(raw), ctypes.POINTER(ctypes.c_char)))
            blob_out = DATA_BLOB()
            if ctypes.windll.crypt32.CryptUnprotectData(ctypes.byref(blob_in), None, None, None, None, 0, ctypes.byref(blob_out)):
                try:
                    return ctypes.string_at(blob_out.pbData, blob_out.cbData).decode("utf-8")
                finally:
                    ctypes.windll.kernel32.LocalFree(blob_out.pbData)
        except Exception:
            return ""
    if token.startswith("b64:"):
        try:
            return base64.b64decode(token[4:]).decode("utf-8")
        except Exception:
            return ""
    return ""


class AIPlugin:
    def __init__(self, config_path: Optional[Path] = None):
        self.config_path = Path(config_path) if config_path else _default_config_path()
        self.config = self.load_config()

    def load_config(self) -> AIConfig:
        if not self.config_path.exists():
            return AIConfig()
        try:
            data = json.loads(self.config_path.read_text(encoding="utf-8"))
            known = {f.name for f in AIConfig.__dataclass_fields__.values()}
            filtered = {k: v for k, v in data.items() if k in known}
            return AIConfig(**filtered)
        except Exception:
            return AIConfig()

    def save_config(self) -> None:
        self.config_path.parent.mkdir(parents=True, exist_ok=True)
        payload = asdict(self.config)
        self.config_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")

    def set_api_key(self, key: str) -> None:
        self.config.api_key_protected = _protect(key.strip())

    def has_api_key(self) -> bool:
        return bool(self.config.api_key_protected)

    def api_key(self) -> str:
        return _unprotect(self.config.api_key_protected)

    def configure(self, provider: str, base_url: str, model: str, api_key: str, enabled: bool = True) -> None:
        provider_changed = provider != self.config.provider
        self.config.provider = provider
        self.config.base_url = base_url.strip()
        self.config.model = model.strip()
        self.config.enabled = enabled
        if api_key:
            self.set_api_key(api_key)
        elif provider_changed:
            self.config.api_key_protected = ""
        self.save_config()

    def _client(self):
        try:
            from openai import OpenAI
        except Exception as exc:
            raise AIPluginError("Install the optional openai package to use AI features.") from exc
        key = self.api_key()
        if not key and self.config.provider != "Custom / OpenAI-compatible":
            raise AIPluginError("Add an API key for this provider.")
        base = self.config.effective_base_url()
        if not base:
            raise AIPluginError("A Base URL is required for this provider.")
        if not base.lower().startswith(("http://", "https://")):
            raise AIPluginError("The Base URL must start with http:// or https://.")
        kwargs: dict[str, Any] = {"api_key": key or "local", "timeout": self.config.timeout_seconds, "max_retries": 1}
        kwargs["base_url"] = base
        return OpenAI(**kwargs)

    def _chat(self, system: str, user: str, json_mode: bool = False) -> str:
        if not self.config.enabled:
            raise AIPluginError("Enable the AI plugin first.")
        client = self._client()
        kwargs: dict[str, Any] = {
            "model": self.config.effective_model(),
            "messages": [{"role": "system", "content": system}, {"role": "user", "content": user}],
            "temperature": self.config.temperature,
            "max_completion_tokens": self.config.max_tokens,
        }
        if json_mode:
            kwargs["response_format"] = {"type": "json_object"}
        last_exc: Exception | None = None
        for _attempt in range(4):
            try:
                response = client.chat.completions.create(**kwargs)
                last_exc = None
                break
            except Exception as exc:
                last_exc = exc
                message = str(exc).lower()
                removed = False
                # Many OpenAI-compatible providers reject optional knobs. Remove
                # one rejected knob per retry instead of failing the whole feature.
                if "max_completion_tokens" in message and "max_completion_tokens" in kwargs:
                    kwargs.pop("max_completion_tokens", None)
                    kwargs["max_tokens"] = self.config.max_tokens
                    removed = True
                elif ("response_format" in message or ("json" in message and json_mode)) and "response_format" in kwargs:
                    kwargs.pop("response_format", None)
                    removed = True
                elif "temperature" in message and any(word in message for word in ("unsupported", "not support", "does not support", "unknown", "invalid")) and "temperature" in kwargs:
                    kwargs.pop("temperature", None)
                    removed = True
                elif "max_tokens" in message and "max_tokens" in kwargs:
                    kwargs.pop("max_tokens", None)
                    removed = True
                if not removed:
                    raise AIPluginError(self._friendly_error(exc)) from exc
        if last_exc is not None:
            raise AIPluginError(self._friendly_error(last_exc)) from last_exc
        if not response.choices:
            raise AIPluginError("The AI provider returned an empty response.")
        return (response.choices[0].message.content or "").strip()

    def _friendly_error(self, exc: Exception) -> str:
        text = str(exc)
        if "401" in text or "invalid_api_key" in text.lower() or "unauthorized" in text.lower():
            return "Authentication failed. Check the API key and provider."
        if "404" in text:
            return "Endpoint or model not found. Check Base URL and model name."
        if "429" in text or "rate" in text.lower():
            return "The provider rate limit was reached. Wait and try again."
        if "timeout" in text.lower():
            return "The AI request timed out. Check the connection and timeout."
        return f"AI request failed: {text[:300]}"

    def test_connection(self) -> tuple[bool, str]:
        try:
            text = self._chat("Reply with exactly: CONNECTED", "Connection test")
            if text:
                return True, f"Connected to {self.config.effective_model() or self.config.provider}."
            return False, "The provider returned an empty message."
        except Exception as exc:
            return False, str(exc)

    def _parse_json(self, text: str) -> dict[str, Any]:
        cleaned = text.strip()
        if cleaned.startswith("```"):
            cleaned = re.sub(r"^```(?:json)?", "", cleaned, flags=re.I).strip()
            cleaned = re.sub(r"```$", "", cleaned).strip()
        try:
            data = json.loads(cleaned)
            return data if isinstance(data, dict) else {}
        except Exception:
            pass
        decoder = json.JSONDecoder()
        for index, char in enumerate(cleaned):
            if char != "{":
                continue
            try:
                data, _end = decoder.raw_decode(cleaned[index:])
            except Exception:
                continue
            if isinstance(data, dict):
                return data
        return {}

    def semantic_category_mapping(self, column: str, values: list[str]) -> dict[str, str]:
        sample = [v for v in dict.fromkeys([str(v) for v in values if str(v).strip()])][:250]
        if not sample:
            return {}
        system = (
            "You are an offline data-standardization assistant. Return only valid JSON. "
            "Group spelling variants, abbreviations, and obvious aliases into one canonical label. "
            "Never invent a category that is not supported by the supplied values. "
            "Preserve proper names unless they are clearly the same entity."
        )
        user = (
            f"Column: {column}\nValues:\n" + json.dumps(sample, ensure_ascii=False) +
            "\n\nReturn JSON: {\"mapping\": {\"original value\": \"canonical value\"}}. "
            "Only include entries that actually change."
        )
        text = self._chat(system, user, json_mode=True)
        data = self._parse_json(text)
        mapping = data.get("mapping", data) if isinstance(data, dict) else {}
        if not isinstance(mapping, dict):
            return {}
        allowed = set(sample)
        clean: dict[str, str] = {}
        for key, value in mapping.items():
            if str(key) in allowed and isinstance(value, str) and value.strip() and value.strip() != str(key):
                clean[str(key)] = value.strip()
        return clean

    def executive_briefing(self, analysis_payload: dict[str, Any]) -> str:
        system = (
            "You write concise executive data-quality briefings. Be factual, specific, and avoid hype. "
            "Mention the health score change, the biggest risks, and 3 prioritized actions. "
            "Do not claim work that the supplied metrics do not support. Plain text, under 220 words."
        )
        user = "Metrics:\n" + json.dumps(analysis_payload, ensure_ascii=False, indent=2, default=str)
        return self._chat(system, user)

    def generate_formula(self, description: str, headers: list[str], sample_rows: list[dict[str, Any]]) -> str:
        system = (
            "You write Excel formulas. Return only one formula that starts with =. "
            "Use standard Excel functions. No markdown, no explanation, no code fences. "
            "Use A1 references and respect the supplied headers and row layout."
        )
        user = (
            f"Request: {description}\nHeaders: {json.dumps(headers, ensure_ascii=False)}\n"
            f"Sample rows: {json.dumps(sample_rows[:5], ensure_ascii=False, default=str)}"
        )
        formula = self._chat(system, user).strip()
        formula = re.sub(r"^```(?:excel)?", "", formula, flags=re.I).strip()
        formula = re.sub(r"```$", "", formula).strip()
        if not formula.startswith("="):
            formula = "=" + formula
        if len(formula) > 1200 or formula.count("(") != formula.count(")"):
            raise AIPluginError("The AI returned an invalid or unbalanced formula.")
        return formula

    def cleanup_plan(self, workbook_payload: dict[str, Any]) -> list[dict[str, Any]]:
        """Ask for a small, whitelisted cleanup plan for one cleaned sheet."""
        system = (
            "You are a conservative Excel data-cleaning planner. Return only valid JSON. "
            "Use ONLY these action types: normalize_category (needs column and mapping), "
            "fill_blank (needs column and value), trim_text (needs column), "
            "normalize_case (needs column and mode=title|upper|lower), "
            "replace_values (needs column and mapping). "
            "Never target a column that is not in the supplied schema. Never guess IDs, dates, or numbers. "
            "Return at most 12 actions that fix real inconsistencies visible in the sample values."
        )
        user = (
            "Sheet profile:\n" + json.dumps(workbook_payload, ensure_ascii=False, indent=2, default=str) +
            "\n\nReturn JSON: {\"actions\": [{\"type\": \"...\", \"column\": \"...\", ...}]}."
        )
        text = self._chat(system, user, json_mode=True)
        data = self._parse_json(text)
        actions = data.get("actions", []) if isinstance(data, dict) else []
        if not isinstance(actions, list):
            return []
        clean: list[dict[str, Any]] = []
        allowed = {"normalize_category", "fill_blank", "trim_text", "normalize_case", "replace_values"}
        for item in actions[:12]:
            if not isinstance(item, dict):
                continue
            kind = str(item.get("type", "")).strip()
            column = str(item.get("column", "")).strip()
            if kind not in allowed or not column:
                continue
            entry: dict[str, Any] = {"type": kind, "column": column}
            if kind in ("normalize_category", "replace_values"):
                mapping = item.get("mapping")
                if not isinstance(mapping, dict) or not mapping:
                    continue
                entry["mapping"] = {str(k): str(v) for k, v in list(mapping.items())[:200] if str(v).strip()}
            elif kind == "fill_blank":
                if "value" not in item or item.get("value") is None:
                    continue
                entry["value"] = item.get("value")
            elif kind == "normalize_case":
                mode = str(item.get("mode", "title")).lower()
                entry["mode"] = mode if mode in ("title", "upper", "lower") else "title"
            clean.append(entry)
        return clean

    def build_worksheet(self, description: str, existing_sheets: list[str], max_rows: int = 25) -> dict[str, Any]:
        """Return a validated table definition for a brand-new worksheet."""
        system = (
            "You design small, practical Excel tables. Return only valid JSON. "
            "The table must be self-contained, use clear headers, realistic sample data, and no merged cells. "
            "Formulas may be included only when they start with =. Do not use markdown."
        )
        user = (
            f"Request: {description}\nExisting sheet names: {json.dumps(existing_sheets, ensure_ascii=False)}\n"
            f"Build between 3 and 8 columns and 5 to {max_rows} rows. "
            "Return JSON exactly like: {\"sheet_name\": \"Q3 Pipeline\", \"columns\": [\"Account\", \"Value\"], "
            "\"rows\": [[\"Acme\", 12000], [\"Globex\", 8000]], \"notes\": \"one sentence\"}."
        )
        text = self._chat(system, user, json_mode=True)
        data = self._parse_json(text)
        if not isinstance(data, dict):
            raise AIPluginError("The model did not return a worksheet object.")
        columns_raw = data.get("columns", [])
        rows_raw = data.get("rows", [])
        if not isinstance(columns_raw, list) or not isinstance(rows_raw, list):
            raise AIPluginError("The AI worksheet is missing columns or rows.")
        columns: list[str] = []
        for raw in columns_raw[:8]:
            name = str(raw).strip() if not isinstance(raw, dict) else str(raw.get("name", "")).strip()
            if name and name not in columns:
                columns.append(name[:80])
        if len(columns) < 2:
            raise AIPluginError("The AI returned too few columns.")
        rows: list[list[Any]] = []
        for raw in rows_raw[:max_rows]:
            if isinstance(raw, dict):
                values = [raw.get(c) for c in columns]
            elif isinstance(raw, (list, tuple)):
                values = list(raw)[:len(columns)]
            else:
                continue
            values += [""] * (len(columns) - len(values))
            rows.append(values)
        if not rows:
            raise AIPluginError("The AI returned no data rows.")
        sheet_name = re.sub(r"[\\/*?\[\]:]", "", str(data.get("sheet_name", "AI_Sheet"))).strip()[:31]
        return {
            "sheet_name": sheet_name or "AI_Sheet",
            "columns": columns,
            "rows": rows,
            "notes": str(data.get("notes", ""))[:400],
        }

    def find_bugs(self, audit_payload: dict[str, Any]) -> str:
        """Plain-English audit of deterministic findings; never edits the workbook."""
        system = (
            "You are a meticulous Excel data-quality auditor. Use only the supplied findings. "
            "Do not invent cells, sheets, or numbers. Return a concise plain-text report with three sections: "
            "BUGS (confirmed), RISKS (needs review), and FIX ORDER (numbered actions). Cite exact sheet/cell when given. "
            "Under 300 words. No markdown tables, no code fences."
        )
        user = "Audit findings:\n" + json.dumps(audit_payload, ensure_ascii=False, indent=2, default=str)
        return self._chat(system, user)


    def chat_reply(self, history: list[dict[str, str]], context: str) -> str:
        """Free-form assistant turn for the Ask AI sidebar."""
        system = (
            "You are Gridsmith, an offline-first Excel data-quality assistant inside a Windows app. "
            "Be concise and practical. You may explain audit findings, propose a safe fix order, draft Excel "
            "formulas, and answer questions about the supplied workbook context. Never invent cells, sheets, "
            "or numbers that are not in the context. If the context is empty, say the workbook is not loaded yet. "
            "Keep answers under 200 words unless asked for detail. Plain text only."
        )
        if context.strip():
            system += "\n\nWorkbook context (trusted app data):\n" + context
        turns: list[str] = []
        for item in history[-12:]:
            role = item.get("role")
            content = str(item.get("content", "")).strip()
            if role in ("user", "assistant") and content:
                who = "User" if role == "user" else "Gridsmith"
                turns.append(f"{who}: {content}")
        if not turns:
            raise AIPluginError("Type a question first.")
        return self._chat(system, "Conversation:\n" + "\n".join(turns))


__all__ = ["AIPlugin", "AIConfig", "AIPluginError", "PROVIDERS", "CONFIG_FILENAME"]
