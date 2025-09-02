import json
from typing import Any, Dict, List, Optional

from config import Config

# OpenAI SDK (v1.x)
try:
    from openai import OpenAI, AzureOpenAI
except Exception:  # pragma: no cover
    OpenAI = None
    AzureOpenAI = None

# Anthropic SDK
try:
    import anthropic
except Exception:  # pragma: no cover
    anthropic = None


def _obj_to_dict(obj: Any) -> Dict[str, Any]:
    """
    Convert SDK response object to plain dict regardless of SDK version.
    """
    if obj is None:
        return {}
    # OpenAI 1.x responses are Pydantic models
    for attr in ("model_dump", "to_dict"):
        if hasattr(obj, attr):
            try:
                return getattr(obj, attr)()
            except Exception:
                pass
    # Fallback to JSON
    for attr in ("model_dump_json", "json"):
        if hasattr(obj, attr):
            try:
                return json.loads(getattr(obj, attr)())
            except Exception:
                pass
    # Last resort
    try:
        return json.loads(str(obj))
    except Exception:
        return {"raw": str(obj)}


class OpenAPIClient:
    """
    Thin wrapper for OpenAI/Azure OpenAI chat.completions.
    Provides a unified interface: make_chat_completion(messages, temperature, max_tokens)
    """

    def __init__(self):
        self.provider = Config.OPENAI_PROVIDER
        self.model = Config.OPENAI_MODEL
        self.client = None
        self.azure_deployment = None

        if self.provider == "openai":
            if not Config.OPENAI_API_KEY:
                raise ValueError("OPENAI_API_KEY is not set")
            if OpenAI is None:
                raise ValueError("openai SDK not installed. pip install openai>=1.40.0")
            # base_url is optional (proxy/self-hosted)
            self.client = OpenAI(api_key=Config.OPENAI_API_KEY, base_url=Config.OPENAI_API_BASE or None)

        elif self.provider == "azure":
            # Azure requires endpoint + deployment + api_version + api_key
            if AzureOpenAI is None:
                raise ValueError("openai SDK (AzureOpenAI) not available. pip install openai>=1.40.0")
            if not Config.AZURE_OPENAI_ENDPOINT:
                raise ValueError("AZURE_OPENAI_ENDPOINT is not set")
            if not Config.AZURE_OPENAI_DEPLOYMENT:
                raise ValueError("AZURE_OPENAI_DEPLOYMENT is not set")
            if not Config.AZURE_OPENAI_API_KEY:
                raise ValueError("AZURE_OPENAI_API_KEY (or OPENAI_API_KEY) is not set")
            self.client = AzureOpenAI(
                azure_endpoint=Config.AZURE_OPENAI_ENDPOINT,
                api_key=Config.AZURE_OPENAI_API_KEY,
                api_version=Config.AZURE_OPENAI_API_VERSION,
            )
            self.azure_deployment = Config.AZURE_OPENAI_DEPLOYMENT
            # For Azure, the "model" parameter in chat.completions.create should be the deployment name
            self.model = self.azure_deployment

        else:
            raise ValueError(f"Unsupported OPENAI_PROVIDER: {self.provider}")

    def make_chat_completion(
        self,
        messages: List[Dict[str, Any]],
        temperature: float = 0.2,
        max_tokens: int = 2000,
        top_p: float = 1.0,
    ) -> Dict[str, Any]:
        """
        Call chat.completions and return the raw response as a plain dict.
        The caller expects OpenAI-like shape: choices[0].message.content
        """
        try:
            resp = self.client.chat.completions.create(
                model=self.model,
                messages=messages,
                temperature=temperature,
                max_tokens=max_tokens,
                top_p=top_p,
            )
            return _obj_to_dict(resp)
        except Exception as e:
            # Return a consistent error shape
            return {
                "object": "chat.completion",
                "choices": [
                    {
                        "index": 0,
                        "finish_reason": "error",
                        "message": {
                            "role": "assistant",
                            "content": f"[OpenAI error] {str(e)}",
                        },
                    }
                ],
                "error": str(e),
            }

    # --------- New: Responses + Code Interpreter helper ---------
    def fill_template_with_code_interpreter(
        self,
        source_path: str,
        template_path: str,
        extra_paths: Optional[List[str]] = None,
        instructions: Optional[str] = None,
        model: Optional[str] = None,
    ) -> bytes:
        """
        Use OpenAI Responses API with the Code Interpreter tool to read the uploaded
        source Excel and template Excel, fill BS / P&L / Cash Flow per template formulas,
        and return the resulting Excel file bytes.

        Notes:
        - Only supported for provider == "openai" (Azure may not support Code Interpreter).
        - Files are uploaded with purpose="assistants" and attached to the response input.
        - The assistant is instructed to save the filled workbook as output.xlsx and
          return it as a file.
        """
        if self.provider != "openai":
            raise ValueError("fill_template_with_code_interpreter requires OPENAI_PROVIDER=openai")
        if not hasattr(self.client, "responses") or not hasattr(self.client, "files"):
            raise ValueError("OpenAI client doesn't expose responses/files APIs. Update openai>=1.40.0")

        use_model = model or self.model or "gpt-4o-mini"

        # 1) Upload files
        uploads: List[Any] = []
        src_up = self.client.files.create(file=open(source_path, "rb"), purpose="assistants")
        uploads.append(src_up)
        tpl_up = self.client.files.create(file=open(template_path, "rb"), purpose="assistants")
        uploads.append(tpl_up)
        if extra_paths:
            for p in extra_paths:
                try:
                    up = self.client.files.create(file=open(p, "rb"), purpose="assistants")
                    uploads.append(up)
                except Exception:
                    continue

        # 2) Build instructions for Code Interpreter
        user_text = (
            (instructions or "").strip()
            or (
                "You are a financial analyst working in a Python notebook. "
                "You are given one or more SOURCE files (Excel, CSV, PDF tables, or text) and a TEMPLATE Excel workbook with formulas. "
                "Task: Read the sources, extract relevant tables/text, map values into the TEMPLATE, and populate its Balance Sheet, P&L, and Cash Flow sheets. "
                "Preserve and use existing formulas in the TEMPLATE wherever present. Do not hardcode formula results if a formula exists. "
                "Write the filled template to an Excel file named output.xlsx and include all original sheets/formats. "
                "If multiple fiscal years exist in the source, fill the corresponding year columns in the template. "
                "Be careful with signs (negatives may be shown in parentheses)."
            )
        )

        # 3) Create response with code_interpreter tool and attached files
        resp = self.client.responses.create(
            model=use_model,
            input=[
                {
                    "role": "user",
                    "content": [
                        {"type": "input_text", "text": user_text},
                    ],
                    # Attach all uploaded files so Code Interpreter can access them
                    "attachments": [{"file_id": up.id} for up in uploads if getattr(up, "id", None)],
                }
            ],
            tools=[{"type": "code_interpreter"}],
        )

        # 4) Find generated file id in outputs
        def _extract_file_id(r: Dict[str, Any]) -> Optional[str]:
            try:
                outputs = r.get("output", [])
                for item in outputs:
                    if item.get("type") in ("output_file", "file"):
                        f = item.get("file") or {}
                        if isinstance(f, dict) and f.get("id"):
                            return f["id"]
                        # Some SDKs may return directly item["id"]
                        if item.get("id"):
                            return item["id"]
                # Also check top-level for tool calls that yielded files
                if "response" in r and isinstance(r["response"], dict):
                    for out in r["response"].get("output", []):
                        if out.get("type") in ("output_file", "file"):
                            f = out.get("file") or {}
                            if isinstance(f, dict) and f.get("id"):
                                return f["id"]
            except Exception:
                pass
            return None

        resp_dict = _obj_to_dict(resp)
        file_id = _extract_file_id(resp_dict)
        if not file_id:
            # As a fallback, search any nested structures for file ids
            def _deep_find_file_id(o: Any) -> Optional[str]:
                if isinstance(o, dict):
                    if o.get("type") in ("output_file", "file"):
                        f = o.get("file") or {}
                        if isinstance(f, dict) and f.get("id"):
                            return f["id"]
                        if o.get("id"):
                            return o["id"]
                    for v in o.values():
                        fid = _deep_find_file_id(v)
                        if fid:
                            return fid
                elif isinstance(o, list):
                    for v in o:
                        fid = _deep_find_file_id(v)
                        if fid:
                            return fid
                return None

            file_id = _deep_find_file_id(resp_dict)

        if not file_id:
            raise RuntimeError(
                "OpenAI did not return a file. Ensure the model has Code Interpreter and instructions save to output.xlsx."
            )

        # 5) Download file content
        content_stream = self.client.files.content(file_id)
        # files.content returns a stream-like object; read() to bytes
        data = content_stream.read() if hasattr(content_stream, "read") else content_stream
        if isinstance(data, str):
            data = data.encode("utf-8", errors="ignore")
        return data


class AnthropicClient:
    """
    Thin wrapper around Anthropic Messages API.
    Exposes make_message(messages, model, max_tokens) to roughly match OpenAI usage.
    """

    def __init__(self):
        if anthropic is None:
            raise ValueError("anthropic SDK not installed. pip install anthropic>=0.33.0")
        if not Config.ANTHROPIC_API_KEY:
            raise ValueError("ANTHROPIC_API_KEY is not set")
        self.client = anthropic.Anthropic(api_key=Config.ANTHROPIC_API_KEY)

    @staticmethod
    def _to_anthropic_messages(messages: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """
        Convert OpenAI-style messages to Anthropic format (list of dicts).
        Each item: {"role": "user"/"assistant", "content": "text"}.
        If content is a list (tool messages etc.), we flatten text parts.
        """
        out: List[Dict[str, Any]] = []
        for m in messages:
            role = m.get("role", "user")
            content = m.get("content", "")
            if isinstance(content, list):
                # Flatten text segments
                text_parts = []
                for part in content:
                    if isinstance(part, dict) and "text" in part:
                        text_parts.append(part["text"])
                    elif isinstance(part, str):
                        text_parts.append(part)
                content = "\n".join(text_parts)
            elif not isinstance(content, str):
                content = str(content)
            out.append({"role": role, "content": content})
        return out

    def make_message(
        self,
        messages: List[Dict[str, Any]],
        model: str = "claude-3-sonnet-20240229",
        max_tokens: int = 1000,
        temperature: float = 0.2,
    ) -> Dict[str, Any]:
        try:
            anthropic_messages = self._to_anthropic_messages(messages)
            resp = self.client.messages.create(
                model=model,
                max_tokens=max_tokens,
                temperature=temperature,
                messages=anthropic_messages,
            )
            # Return as dict for jsonify
            return _obj_to_dict(resp)
        except Exception as e:
            return {
                "type": "message",
                "role": "assistant",
                "content": [{"type": "text", "text": f"[Anthropic error] {str(e)}"}],
                "error": str(e),
            }