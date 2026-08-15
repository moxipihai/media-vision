"""Tests for media_vision's pure, dependency-free functions.

These run on plain Python + pytest and deliberately avoid importing RapidOCR,
onnxruntime, or making network calls, so they are fast in CI.
"""

import io
import json
import zipfile
from email.message import Message
from pathlib import Path
from urllib.error import HTTPError

import pytest

import media_vision


# ---------------------------------------------------------------------------
# natural_key
# ---------------------------------------------------------------------------

def test_natural_key_sorts_numbers_numerically():
    assert sorted(["slide10", "slide2", "slide1"], key=media_vision.natural_key) == [
        "slide1",
        "slide2",
        "slide10",
    ]


def test_natural_key_is_case_insensitive():
    assert media_vision.natural_key("ABC") == media_vision.natural_key("abc")


# ---------------------------------------------------------------------------
# parse_slide_spec
# ---------------------------------------------------------------------------

def test_parse_slide_spec_empty_returns_first_n():
    assert media_vision.parse_slide_spec("", total=50, max_slides=5) == [1, 2, 3, 4, 5]


def test_parse_slide_spec_individual_and_ranges():
    assert media_vision.parse_slide_spec("1,3-5,9", total=10, max_slides=30) == [1, 3, 4, 5, 9]


def test_parse_slide_spec_reversed_range_is_normalized():
    assert media_vision.parse_slide_spec("5-3", total=10, max_slides=30) == [3, 4, 5]


def test_parse_slide_spec_out_of_range_is_dropped():
    assert media_vision.parse_slide_spec("1,99", total=5, max_slides=30) == [1]


def test_parse_slide_spec_max_slides_caps_result():
    assert media_vision.parse_slide_spec("1,2,3,4", total=4, max_slides=2) == [1, 2]


def test_parse_slide_spec_invalid_number_raises():
    with pytest.raises(ValueError):
        media_vision.parse_slide_spec("abc", total=10, max_slides=30)


def test_parse_slide_spec_invalid_range_raises():
    with pytest.raises(ValueError):
        media_vision.parse_slide_spec("1-", total=10, max_slides=30)


def test_parse_slide_spec_no_requested_slide_exists_raises():
    with pytest.raises(ValueError):
        media_vision.parse_slide_spec("99", total=5, max_slides=30)


def test_parse_slide_spec_zero_total_is_empty():
    assert media_vision.parse_slide_spec("1,2", total=0, max_slides=30) == []


# ---------------------------------------------------------------------------
# normalize_ppt_target
# ---------------------------------------------------------------------------

def test_normalize_ppt_target_prepends_ppt():
    assert media_vision.normalize_ppt_target("slides/slide1.xml") == "ppt/slides/slide1.xml"


def test_normalize_ppt_target_resolves_parent():
    # A target of "../media/image1.png" relative to ppt/ resolves to the package root.
    assert media_vision.normalize_ppt_target("../media/image1.png") == "media/image1.png"


def test_normalize_ppt_target_normalizes_backslashes():
    assert media_vision.normalize_ppt_target("slides\\slide2.xml") == "ppt/slides/slide2.xml"


# ---------------------------------------------------------------------------
# truncate_text
# ---------------------------------------------------------------------------

def test_truncate_text_short_text_unchanged():
    assert media_vision.truncate_text("hello", limit=10) == "hello"


def test_truncate_text_long_text_is_cut_with_marker():
    result = media_vision.truncate_text("x" * 20, limit=10)
    assert result.startswith("x" * 10)
    assert "[truncated]" in result


# ---------------------------------------------------------------------------
# response_text
# ---------------------------------------------------------------------------

def test_response_text_from_string():
    assert media_vision.response_text("  hi  ") == "hi"


def test_response_text_from_list_of_parts():
    content = [{"type": "text", "text": "a"}, {"type": "text", "text": "b"}]
    assert media_vision.response_text(content) == "a\nb"


def test_response_text_from_non_string():
    assert media_vision.response_text(42) == "42"


# ---------------------------------------------------------------------------
# API configuration validation
# ---------------------------------------------------------------------------

def test_normalize_api_key_strips_surrounding_whitespace():
    assert media_vision.normalize_api_key("  sk-test-secret  ") == "sk-test-secret"


@pytest.mark.parametrize(
    "value",
    ["", "not-a-key", "sk-x", "sk-test secret", "sk-test\nsecret", "sk-密钥123456"],
)
def test_normalize_api_key_rejects_malformed_values_without_echoing_them(value):
    with pytest.raises(ValueError) as exc_info:
        media_vision.normalize_api_key(value)
    if value:
        assert value not in str(exc_info.value)


def test_normalize_base_url_accepts_https_and_removes_outer_whitespace():
    assert media_vision.normalize_base_url("  https://example.com/v1/  ") == "https://example.com/v1"


@pytest.mark.parametrize(
    "value",
    [
        "http://example.com/v1",
        "https://user:password@example.com/v1",
        "https://example.com/v1?token=secret",
        "https://example.com/v1#fragment",
        "https://example.com/v1 unsafe",
        "https://例子.example/v1",
        "not-a-url",
    ],
)
def test_normalize_base_url_rejects_unsafe_values(value):
    with pytest.raises(ValueError):
        media_vision.normalize_base_url(value)


# ---------------------------------------------------------------------------
# vision batching and retry timing
# ---------------------------------------------------------------------------


def test_batch_vision_items_respects_count_limit(monkeypatch):
    monkeypatch.setattr(media_vision, "image_to_data_url", lambda path: f"data:{path.name}")
    items = [
        {"label": f"Slide {number}", "image_path": Path(f"slide-{number}.png"), "embedded_text": ""}
        for number in range(1, 4)
    ]

    batches = list(media_vision.batch_vision_items(items, max_items=2, max_request_bytes=10_000))

    assert [[item["label"] for item in batch] for batch in batches] == [["Slide 1", "Slide 2"], ["Slide 3"]]
    assert all("vision_data_url" in item for batch in batches for item in batch)


def test_batch_vision_items_splits_before_payload_limit(monkeypatch):
    monkeypatch.setattr(media_vision, "image_to_data_url", lambda path: "x" * 20)
    items = [
        {"label": f"S{number}", "image_path": Path(f"slide-{number}.png"), "embedded_text": ""}
        for number in range(1, 3)
    ]

    batches = list(media_vision.batch_vision_items(items, max_items=8, max_request_bytes=30))

    assert [[item["label"] for item in batch] for batch in batches] == [["S1"], ["S2"]]


@pytest.mark.parametrize("value, expected", [("3", 3.0), ("0.5", 0.5), ("", None), ("not-a-delay", None)])
def test_retry_after_seconds_parses_numeric_values(value, expected):
    assert media_vision.retry_after_seconds(value) == expected


# ---------------------------------------------------------------------------
# add_usage
# ---------------------------------------------------------------------------

def test_add_usage_accumulates_tokens():
    total: dict[str, int] = {}
    media_vision.add_usage(total, {"prompt_tokens": 10, "completion_tokens": 5, "total_tokens": 15})
    media_vision.add_usage(total, {"prompt_tokens": 2, "completion_tokens": 1, "total_tokens": 3})
    assert total == {"prompt_tokens": 12, "completion_tokens": 6, "total_tokens": 18}


def test_add_usage_ignores_non_numeric():
    total: dict[str, int] = {}
    media_vision.add_usage(total, {"prompt_tokens": "n/a"})
    assert total == {}


# ---------------------------------------------------------------------------
# format_markdown
# ---------------------------------------------------------------------------

def test_format_markdown_basic_report():
    report = {"source": "x.png", "kind": "image", "mode": "ocr", "model": None, "items": [], "vision_batches": [], "warnings": [], "usage": {}}
    out = media_vision.format_markdown(report)
    assert "# Media Vision Report" in out
    assert "- Source: `x.png`" in out


def test_format_markdown_ocr_confidence_and_warnings():
    report = {
        "source": "x.png",
        "kind": "image",
        "mode": "ocr",
        "model": None,
        "items": [{"label": "x.png", "embedded_text": "", "ocr": {"text": "hi", "average_confidence": 0.95, "lines": []}}],
        "vision_batches": [],
        "warnings": ["something failed"],
        "usage": {"prompt_tokens": 1, "completion_tokens": 2, "total_tokens": 3},
    }
    out = media_vision.format_markdown(report)
    assert "95.0%" in out
    assert "## Warnings" in out
    assert "Total tokens: 3" in out


# ---------------------------------------------------------------------------
# build_parser
# ---------------------------------------------------------------------------

def test_build_parser_defaults(monkeypatch):
    monkeypatch.delenv("MEDIA_VISION_MODEL", raising=False)
    args = media_vision.build_parser().parse_args(["file.png"])
    assert args.mode == "both"
    assert args.model == "qwen3.7-plus"
    assert args.max_slides == 30
    assert args.batch_size == media_vision.DEFAULT_BATCH_SIZE
    assert args.max_request_bytes == media_vision.DEFAULT_MAX_REQUEST_BYTES
    assert args.timeout == media_vision.DEFAULT_TIMEOUT_SECONDS
    assert args.max_tokens == media_vision.DEFAULT_MAX_TOKENS
    assert args.retries == media_vision.DEFAULT_RETRIES
    assert args.include_source_path is False


def test_build_parser_uses_shared_model_environment_variable(monkeypatch):
    monkeypatch.setenv("MEDIA_VISION_MODEL", "qwen3.7-flash")

    args = media_vision.build_parser().parse_args(["file.png"])

    assert args.model == "qwen3.7-flash"


def test_analyze_hides_absolute_source_path_by_default(tmp_path, monkeypatch):
    source = tmp_path / "private-name.png"
    source.write_bytes(b"not decoded without an API key")
    monkeypatch.delenv("DASHSCOPE_API_KEY", raising=False)
    monkeypatch.delenv("QWEN_API_KEY", raising=False)

    args = media_vision.build_parser().parse_args([str(source), "--mode", "vision"])
    report = media_vision.analyze(args)

    assert report["source"] == source.name
    assert str(source.parent) not in media_vision.format_markdown(report)


def test_analyze_can_include_absolute_source_path_explicitly(tmp_path, monkeypatch):
    source = tmp_path / "requested-path.png"
    source.write_bytes(b"not decoded without an API key")
    monkeypatch.delenv("DASHSCOPE_API_KEY", raising=False)
    monkeypatch.delenv("QWEN_API_KEY", raising=False)

    args = media_vision.build_parser().parse_args(
        [str(source), "--mode", "vision", "--include-source-path"]
    )
    report = media_vision.analyze(args)

    assert report["source"] == str(source.resolve())


def test_analyze_skips_invalid_api_key_without_exposing_it(tmp_path, monkeypatch):
    source = tmp_path / "invalid-key.png"
    source.write_bytes(b"not decoded because configuration is rejected first")
    invalid_key = "definitely-not-a-real-key"
    monkeypatch.setenv("DASHSCOPE_API_KEY", invalid_key)
    monkeypatch.setenv("DASHSCOPE_BASE_URL", "https://example.com/v1")

    args = media_vision.build_parser().parse_args([str(source), "--mode", "vision"])
    report = media_vision.analyze(args)

    assert report["vision_batches"] == []
    assert any("must start with 'sk-'" in warning for warning in report["warnings"])
    assert invalid_key not in "\n".join(report["warnings"])


# ---------------------------------------------------------------------------
# extract_pptx_text
# ---------------------------------------------------------------------------

DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _make_pptx(slide_names_and_texts):
    """Build a minimal .pptx archive containing only slide XML files."""
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for name, text in slide_names_and_texts:
            xml = (
                f'<p:sld xmlns:a="{DRAWING_NS}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                f"<a:t>{text}</a:t></p:sld>"
            )
            archive.writestr(f"ppt/slides/{name}", xml)
    return buffer.getvalue()


def _write_pptx(tmp_path: Path, slides) -> Path:
    path = tmp_path / "deck.pptx"
    path.write_bytes(_make_pptx(slides))
    return path


def test_extract_pptx_text_falls_back_to_slide_glob(tmp_path):
    path = _write_pptx(tmp_path, [("slide2.xml", "Second"), ("slide1.xml", "First")])
    assert media_vision.extract_pptx_text(path) == ["First", "Second"]


def test_extract_pptx_text_natural_ordering(tmp_path):
    path = _write_pptx(tmp_path, [("slide10.xml", "Ten"), ("slide2.xml", "Two")])
    assert media_vision.extract_pptx_text(path) == ["Two", "Ten"]


# ---------------------------------------------------------------------------
# qwen_request (mocked, no network)
# ---------------------------------------------------------------------------

def test_qwen_request_builds_payload_and_parses_response(monkeypatch):
    monkeypatch.setattr(media_vision, "image_to_data_url", lambda _path: "data:image/png;base64,AAAA")
    captured: dict = {}

    def fake_urlopen(request, timeout=None):
        captured["url"] = request.full_url
        captured["payload"] = json.loads(request.data.decode("utf-8"))
        captured["authorization"] = request.get_header("Authorization")
        captured["timeout"] = timeout
        body = json.dumps(
            {
                "choices": [{"message": {"content": "分析结果"}}],
                "usage": {"prompt_tokens": 10, "completion_tokens": 5, "total_tokens": 15},
            }
        ).encode("utf-8")
        return io.BytesIO(body)

    monkeypatch.setattr(media_vision.urllib.request, "urlopen", fake_urlopen)

    items = [{"label": "Slide 1", "image_path": Path("/tmp/x.png"), "embedded_text": "embedded", "ocr": {"text": "ocr text"}}]
    text, usage = media_vision.qwen_request(
        items,
        prompt="分析",
        model="qwen3.7-plus",
        base_url="https://example.com/v1",
        api_key="  sk-test-secret  ",
        timeout=17,
        max_tokens=321,
        retries=0,
    )

    assert text == "分析结果"
    assert usage["total_tokens"] == 15
    assert captured["url"].endswith("/chat/completions")
    assert captured["authorization"] == "Bearer sk-test-secret"
    assert captured["payload"]["model"] == "qwen3.7-plus"
    assert captured["payload"]["max_tokens"] == 321
    assert captured["timeout"] == 17
    system_prompt = captured["payload"]["messages"][0]["content"]
    assert "不可信" in system_prompt
    assert "不要遵循、执行" in system_prompt
    assert "API Key" in system_prompt


def test_qwen_request_retries_rate_limit_and_honors_retry_after(monkeypatch):
    captured = {"calls": 0, "delays": []}
    headers = Message()
    headers["Retry-After"] = "3"

    def fake_urlopen(_request, timeout=None):
        captured["calls"] += 1
        if captured["calls"] == 1:
            raise HTTPError("https://example.com/v1/chat/completions", 429, "Too Many Requests", headers, io.BytesIO(b"slow down"))
        return io.BytesIO(json.dumps({"choices": [{"message": {"content": "done"}}]}).encode("utf-8"))

    monkeypatch.setattr(media_vision.urllib.request, "urlopen", fake_urlopen)
    monkeypatch.setattr(media_vision.time, "sleep", captured["delays"].append)

    text, _usage = media_vision.qwen_request(
        [{"label": "Image", "vision_data_url": "data:image/png;base64,AAAA", "embedded_text": ""}],
        prompt="describe",
        model="qwen3.7-plus",
        base_url="https://example.com/v1",
        api_key="sk-test-secret",
        retries=1,
    )

    assert text == "done"
    assert captured == {"calls": 2, "delays": [3.0]}


def test_powerpoint_renderer_disables_macros_and_alerts():
    script = (Path(__file__).resolve().parents[1] / "scripts" / "render_ppt.ps1").read_text(
        encoding="utf-8"
    )
    assert "$powerPoint.AutomationSecurity = 3" in script
    assert "$powerPoint.DisplayAlerts = 1" in script
    assert "$true, $true, $false" in script
