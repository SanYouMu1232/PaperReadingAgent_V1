"""
LLM API client — multi-provider with retry logic.

Supports: DeepSeek (default), Anthropic, OpenAI, and any OpenAI-compatible custom endpoint.
All behavior is driven by .env configuration. No provider is hardcoded.
"""
import json
import time
import re
import base64
import os
from pathlib import Path

from src.config import (
    MAX_RETRIES, RETRY_BASE_DELAY, LLM_TIMEOUT, VISION_TIMEOUT,
    MAX_TOKENS_EXTRACTION, TEMPERATURE_EXTRACTION,
    get_provider_config, ensure_api_key, provider_has_vision,
)


class LLMClient:
    """Multi-provider LLM client.

    Provider selection (priority):
    1. Constructor `provider` argument
    2. .env LLM_PROVIDER
    3. Default: "deepseek"
    """

    def __init__(self, provider: str | None = None, model: str | None = None):
        cfg = get_provider_config(provider)
        self.provider = cfg["provider"]
        self.model = model or cfg["model"]
        self.api_key = cfg["api_key"]
        self.base_url = cfg.get("base_url")
        self.has_vision = cfg["has_vision"]
        self.sdk = cfg["sdk"]

        if not self.api_key:
            ensure_api_key(self.provider)
            cfg = get_provider_config(self.provider)
            self.api_key = cfg["api_key"]

        if not self.api_key:
            raise RuntimeError(
                f"No API key found for provider '{self.provider}'. "
                f"Run: python -m src.main --setup"
            )

        # Instantiate underlying client
        if self.sdk == "anthropic":
            from anthropic import Anthropic
            self._client = Anthropic(api_key=self.api_key)
        elif self.sdk == "openai":
            from openai import OpenAI
            kwargs = {"api_key": self.api_key}
            if self.base_url:
                kwargs["base_url"] = self.base_url.rstrip("/") + "/v1"
            self._client = OpenAI(**kwargs)
        else:
            raise ValueError(f"Unsupported SDK type: {self.sdk}")

    def chat(
        self,
        messages: list[dict],
        system_prompt: str = "",
        temperature: float = TEMPERATURE_EXTRACTION,
        max_tokens: int = MAX_TOKENS_EXTRACTION,
        timeout: int = LLM_TIMEOUT,
    ) -> str:
        """Send a chat completion request with retry logic."""
        last_error = None

        for attempt in range(MAX_RETRIES):
            try:
                if self.sdk == "anthropic":
                    return self._anthropic_chat(messages, system_prompt, temperature, max_tokens, timeout)
                else:
                    return self._openai_chat(messages, system_prompt, temperature, max_tokens, timeout)
            except Exception as e:
                last_error = str(e)
                if attempt < MAX_RETRIES - 1:
                    delay = RETRY_BASE_DELAY ** (attempt + 1)
                    print(f"[LLM] Attempt {attempt + 1} failed: {e}. Retrying in {delay:.1f}s...")
                    time.sleep(delay)
                else:
                    raise RuntimeError(
                        f"LLM request failed after {MAX_RETRIES} attempts: {last_error}"
                    ) from e

        raise RuntimeError(f"LLM request failed: {last_error}")

    def figure_placement_chat(
        self,
        user_prompt: str,
        system_prompt: str = "",
        timeout: int = LLM_TIMEOUT,
    ) -> dict | None:
        """Send a figure placement request with low temperature for stable JSON.

        Returns the parsed JSON dict, or None on failure.
        Automatically retries on JSON parse failure.
        """
        for attempt in range(MAX_RETRIES):
            try:
                raw = self.chat(
                    messages=[{"role": "user", "content": user_prompt}],
                    system_prompt=system_prompt,
                    temperature=0.1,
                    max_tokens=3000,
                    timeout=timeout,
                )
                # Parse JSON from response
                return _parse_figure_placement_json(raw)
            except json.JSONDecodeError as e:
                if attempt < MAX_RETRIES - 1:
                    print(f"[figure_placer] JSON parse failed, retrying... ({e})")
                    user_prompt = (
                        f"The previous JSON response was invalid. Error: {e}\n"
                        f"Please output ONLY valid JSON. No markdown fences, "
                        f"no text outside the JSON object.\n\n{user_prompt}"
                    )
                else:
                    print(f"[figure_placer] Failed to parse placement JSON "
                          f"after {MAX_RETRIES} attempts")
                    return None
            except Exception as e:
                if attempt < MAX_RETRIES - 1:
                    print(f"[figure_placer] Placement request failed, "
                          f"retrying... ({e})")
                else:
                    print(f"[figure_placer] Placement request failed: {e}")
                    return None

        return None

    def _anthropic_chat(self, messages, system_prompt, temperature, max_tokens, timeout):
        from anthropic import NOT_GIVEN
        system = system_prompt if system_prompt else NOT_GIVEN()

        # Ensure messages are in Anthropic format
        formatted = []
        for m in messages:
            role = m.get("role", "user")
            content = m.get("content", "")
            if isinstance(content, str):
                content = [{"type": "text", "text": content}]
            formatted.append({"role": role, "content": content})

        response = self._client.messages.create(
            model=self.model,
            max_tokens=max_tokens,
            temperature=temperature,
            system=system,
            messages=formatted,
            timeout=timeout,
        )
        return response.content[0].text

    def _openai_chat(self, messages, system_prompt, temperature, max_tokens, timeout):
        full_messages = []
        if system_prompt:
            full_messages.append({"role": "system", "content": system_prompt})

        for m in messages:
            role = m.get("role", "user")
            content = m.get("content", "")
            # Flatten list content to string if needed (non-vision chat)
            if isinstance(content, list):
                text_parts = [p["text"] for p in content if p.get("type") == "text"]
                content = "\n".join(text_parts) if text_parts else ""
            full_messages.append({"role": role, "content": content})

        response = self._client.chat.completions.create(
            model=self.model,
            messages=full_messages,
            temperature=temperature,
            max_tokens=max_tokens,
            timeout=timeout,
        )
        return response.choices[0].message.content

    # ------------------------------------------------------------------
    # Image classification
    # ------------------------------------------------------------------

    def classify_image(
        self,
        image_path: str,
        system_prompt: str,
        paper_context: str = "",
        timeout: int = VISION_TIMEOUT,
        caption_hint: str = "",
    ) -> dict:
        """Classify an image. Uses Vision API if available, otherwise uses captions + heuristics.

        Args:
            image_path: Path to image file.
            system_prompt: Classification prompt (unused for heuristics).
            paper_context: Paper text snippet for context.
            timeout: API timeout.
            caption_hint: Figure caption text extracted from near the image in the PDF.
                          This is the PRIMARY signal for heuristic classification.

        Returns dict with keys: category, caption, confidence
        """
        if self.has_vision:
            return self._vision_classify(image_path, system_prompt, paper_context, timeout)
        else:
            return self._heuristic_classify(image_path, caption_hint, paper_context)

    def _vision_classify(self, image_path, system_prompt, paper_context, timeout) -> dict:
        """Use Vision API (Anthropic / OpenAI) for image classification."""
        with open(image_path, "rb") as f:
            image_data = f.read()

        ext = Path(image_path).suffix.lower()
        media_map = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
                     ".gif": "image/gif", ".webp": "image/webp"}
        media_type = media_map.get(ext, "image/png")
        b64 = base64.b64encode(image_data).decode("utf-8")

        user_content = []
        if paper_context:
            user_content.append({"type": "text", "text": f"Paper context:\n{paper_context[:2000]}"})
        user_content.append({
            "type": "image",
            "source": {"type": "base64", "media_type": media_type, "data": b64},
        })

        messages = [{"role": "user", "content": user_content}]

        last_error = None
        for attempt in range(MAX_RETRIES):
            try:
                if self.sdk == "anthropic":
                    raw = self._anthropic_chat(messages, system_prompt, 0.0, 200, timeout)
                else:
                    raw = self._openai_vision_chat(image_data, media_type, system_prompt, paper_context, timeout)
                return self._parse_classification_json(raw)
            except Exception as e:
                last_error = str(e)
                if attempt < MAX_RETRIES - 1:
                    time.sleep(RETRY_BASE_DELAY ** (attempt + 1))

        return {"category": "other", "caption": "", "confidence": "low", "error": last_error}

    def _openai_vision_chat(self, image_data, media_type, system_prompt, paper_context, timeout):
        b64 = base64.b64encode(image_data).decode("utf-8")
        content = []
        if paper_context:
            content.append({"type": "text", "text": f"Paper context:\n{paper_context[:2000]}"})
        content.append({"type": "image_url", "image_url": {"url": f"data:{media_type};base64,{b64}"}})

        messages = [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": content},
        ]
        response = self._client.chat.completions.create(
            model=self.model, messages=messages,
            temperature=0.0, max_tokens=200, timeout=timeout,
        )
        return response.choices[0].message.content

    # ------------------------------------------------------------------
    # Keyword dictionaries for caption-based image classification
    # ------------------------------------------------------------------
    _CAPTION_KEYWORDS: dict[str, list[list[str]]] = {
        "study_area_map": [
            ["研究区", "研究区域", "研究区位置", "研究区概况", "区位", "地理位置"],
            ["Study Area", "Study Region", "Location of the Study", "Geographic Location",
             "Map of the Study", "Overview of the Study Area"],
        ],
        "research_framework": [
            ["研究框架", "分析框架", "理论框架", "概念框架", "框架图", "研究思路",
             "研究设想", "研究设计", "分析思路", "总体框架"],
            ["Framework", "Conceptual Framework", "Theoretical Framework",
             "Analytical Framework", "Research Framework", "Research Design"],
        ],
        "technical_roadmap": [
            ["技术路线", "技术路线图", "技术流程", "流程图", "方法流程", "研究流程",
             "工作流程", "实验流程", "处理流程", "分析流程", "方法框架"],
            ["Technical Roadmap", "Workflow", "Flowchart", "Technical Route",
             "Methodology Flow", "Process Flow", "Methodological Framework"],
        ],
        "core_result": [
            ["结果", "结果分析", "结果与", "分析结果", "实验结果", "模拟结果",
             "预测结果", "精度评价", "精度验证", "验证结果", "空间分布",
             "时空", "变化", "格局", "趋势", "对比", "比较",
             "驱动力", "驱动因子", "影响因子", "影响因素", "贡献率",
             "土地利用", "转移矩阵", "动态度", "地类", "分类结果",
             "相关性", "回归", "显著性", "统计", "系数",
             "XGBoost", "GeoDetector", "SHAP", "重要性", "PLUS", "FLUS",
             "CA-Markov", "ANN", "预测", "模拟", "多情景", "情景分析"],
            ["Result", "Finding", "Output", "Accuracy", "Validation",
             "Spatial Distribution", "Temporal", "Change", "Trend", "Pattern",
             "Comparison", "Correlation", "Regression", "Significance",
             "Driving Force", "Driver", "Factor", "Contribution",
             "XGBoost", "SHAP", "Importance", "Prediction", "Simulation",
             "Scenario", "Land Use", "Classification", "LULC"],
        ],
        "model_structure": [
            ["模型结构", "模型架构", "网络结构", "ANN结构", "神经网络",
             "结构图", "模型示意", "模型框架", "Bayesian", "贝叶斯网络",
             "XGBoost模型", "随机森林模型"],
            ["Model Architecture", "Network Structure", "Model Structure",
             "Neural Network", "Bayesian Network", "DAG", "XGBoost Model"],
        ],
    }

    @classmethod
    def _classify_by_caption(cls, caption_text: str) -> dict | None:
        """Classify image from caption text. Returns original caption as caption field."""
        if not caption_text or len(caption_text.strip()) < 3:
            return None

        text = caption_text.strip()
        text_lower = text.lower()

        scores: dict[str, int] = {}
        for category, keyword_groups in cls._CAPTION_KEYWORDS.items():
            score = 0
            for group in keyword_groups:
                for kw in group:
                    if kw.lower() in text_lower:
                        score += len(kw)
            if score > 0:
                scores[category] = score

        if not scores:
            return None

        best_cat = max(scores, key=scores.get)
        total_score = sum(scores.values())
        if len(scores) == 1 and scores[best_cat] >= 4:
            confidence = "high"
        elif scores[best_cat] / total_score >= 0.65:
            confidence = "medium"
        else:
            confidence = "low"

        # Use original caption — don't replace with generic name
        # Clean up: remove URLs, journal footers, excessive whitespace
        caption = re.sub(r'https?://\S+', '', caption_text).strip()
        caption = ' '.join(caption.split())  # normalize whitespace
        if len(caption) > 100:
            caption = caption[:100]

        return {"category": best_cat, "caption": caption, "confidence": confidence}

    def _heuristic_classify(
        self,
        image_path: str,
        caption_hint: str = "",
        paper_context: str = "",
    ) -> dict:
        """Image classification for providers without Vision API.

        Priority (highest to lowest):
        1. Figure caption/title text — keyword matching (图题识别)
        2. Surrounding text / sub-caption — keyword matching (图注识别)
        3. Page position heuristics (early → framework, mid → results, etc.)
        4. Image size and aspect ratio rules (宽高比、面积)

        Returns dict with keys: category, caption, confidence.
        """
        from PIL import Image
        import re

        # --- Priority 1: Caption text classification ---
        if caption_hint:
            result = self._classify_by_caption(caption_hint)
            if result:
                result["confidence"] = result.get("confidence", "medium")
                return result

        # --- Fall back to image properties ---
        try:
            img = Image.open(image_path)
            w, h = img.size
        except Exception:
            return {"category": "other", "caption": "", "confidence": "low"}

        area = w * h
        aspect = w / h if h > 0 else 1.0
        fname = os.path.basename(image_path)

        page_num = None
        m = re.search(r'page(\d+)', fname)
        if m:
            page_num = int(m.group(1))

        # --- Priority 2: Tiny → logo ---
        if area < 10000:
            return {"category": "logo", "caption": "", "confidence": "medium"}

        # --- Priority 3: Page position ---(captions empty; no generic name)
        if page_num and page_num <= 2:
            if 0.6 < aspect < 2.2 and area < 800000:
                return {"category": "research_framework", "caption": "", "confidence": "low"}
            if area < 400000:
                return {"category": "study_area_map", "caption": "", "confidence": "low"}

        if page_num and 3 <= page_num <= 6:
            if 1.2 < aspect < 3.0 and area < 500000:
                return {"category": "technical_roadmap", "caption": "", "confidence": "low"}

        # --- Priority 4: Size and aspect ratio ---
        if area > 1000000:
            return {"category": "core_result", "caption": "", "confidence": "low"}
        if aspect > 2.5 and area > 200000:
            return {"category": "core_result", "caption": "", "confidence": "low"}
        if aspect < 0.5 and area > 200000:
            if page_num and page_num <= 4:
                return {"category": "technical_roadmap", "caption": "", "confidence": "low"}
            return {"category": "core_result", "caption": "", "confidence": "low"}
        if page_num and page_num > 5:
            return {"category": "core_result", "caption": "", "confidence": "low"}
        if 0.5 < aspect < 2.0:
            if area < 400000:
                return {"category": "research_framework", "caption": "", "confidence": "low"}
            return {"category": "model_structure", "caption": "", "confidence": "low"}

        return {"category": "other", "caption": "", "confidence": "low"}

    @staticmethod
    def _parse_classification_json(raw: str) -> dict:
        """Parse JSON from classification response. Handles markdown fences."""
        text = raw.strip()
        if text.startswith("```"):
            lines = text.splitlines()
            if lines[0].startswith("```"):
                lines = lines[1:]
            if lines and lines[-1].strip() == "```":
                lines = lines[:-1]
            text = "\n".join(lines)
        try:
            return json.loads(text)
        except json.JSONDecodeError:
            import re
            m = re.search(r'\{[^{}]*\}', text)
            if m:
                try:
                    return json.loads(m.group())
                except json.JSONDecodeError:
                    pass
            return {"category": "other", "caption": "", "confidence": "low"}


# ==========================================================================
# Structured Extraction helpers
# ==========================================================================

class StructuredExtractionResult:
    """Container for structured paper extraction data."""

    def __init__(self, data: dict):
        self._data = data

    def __getattr__(self, name):
        if name in self._data:
            return self._data[name]
        for k, v in self._data.items():
            if isinstance(v, dict) and name in v:
                return v[name]
        return ""

    def get(self, key, default=""):
        return self._data.get(key, default)

    @property
    def all_fields(self) -> dict:
        return dict(self._data)

    def to_dict(self) -> dict:
        return dict(self._data)


def extract_structured_info(
    client: LLMClient,
    paper_text: str,
    system_prompt: str,
) -> StructuredExtractionResult:
    """Send paper text to LLM for structured information extraction.

    Retries once on JSON parse failure with a repair prompt.
    """
    user_msg = (
        f"Please analyze this academic paper and extract structured "
        f"information as specified:\n\n{paper_text}"
    )

    for attempt in range(2):
        try:
            raw = client.chat(
                messages=[{"role": "user", "content": user_msg}],
                system_prompt=system_prompt,
            )
            data = parse_extraction_json(raw)
            return StructuredExtractionResult(data)

        except json.JSONDecodeError as e:
            if attempt == 0:
                print(f"[LLM] JSON parse failed, requesting repair... ({e})")
                user_msg = (
                    f"The previous JSON response was invalid. Error: {e}\n"
                    f"Please output ONLY valid JSON. No markdown fences, "
                    f"no text outside the JSON object.\n\n"
                    f"Original paper text:\n{paper_text[:3000]}..."
                )
            else:
                raise RuntimeError(f"Failed to parse LLM JSON after retry: {e}") from e

        except Exception as e:
            if attempt == 0:
                print(f"[LLM] Extraction failed, retrying... ({e})")
            else:
                raise


def parse_extraction_json(raw: str) -> dict:
    """Parse LLM extraction JSON. Handles markdown code fences."""
    text = raw.strip()
    if text.startswith("```"):
        lines = text.splitlines()
        if lines[0].startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip().startswith("```"):
            lines = lines[:-1]
        text = "\n".join(lines)

    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end != -1 and end > start:
        text = text[start:end + 1]

    return json.loads(text)


def _parse_figure_placement_json(raw: str) -> dict:
    """Parse LLM figure placement JSON. Handles markdown code fences.

    Returns a dict with 'selected_figures' and 'rejected_figures' keys.
    Raises json.JSONDecodeError on parse failure (so caller can retry).
    """
    text = raw.strip()
    if text.startswith("```"):
        lines = text.splitlines()
        if lines[0].startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip().startswith("```"):
            lines = lines[:-1]
        text = "\n".join(lines)

    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end != -1 and end > start:
        text = text[start:end + 1]

    data = json.loads(text)  # Let JSONDecodeError propagate to trigger retry

    if "selected_figures" not in data:
        data["selected_figures"] = []
    if "rejected_figures" not in data:
        data["rejected_figures"] = []

    return data
