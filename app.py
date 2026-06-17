from __future__ import annotations

import os
import re
import sys
import time
import shutil
import zipfile
import subprocess
from pathlib import Path
from datetime import datetime

import streamlit as st

ROOT = Path(__file__).resolve().parent
PAPERS_DIR = ROOT / "2.papers"
OUTPUT_DIR = ROOT / "3.output"

PAPERS_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)


LENGTH_OPTIONS = {
    "精简版（约 1200—2500 字）": "compact",
    "标准版（约 2500—4500 字）": "standard",
    "详细版（约 4500—9000 字）": "detailed",
    "自定义字数": "custom",
}

PROGRESS_STEPS = {
    1: (10, "正在提取 PDF 文本…"),
    2: (24, "正在提取图片…"),
    3: (40, "正在调用 DeepSeek 解析论文…"),
    4: (62, "正在筛选可插入图片…"),
    5: (78, "正在生成阅读笔记 Word…"),
    6: (91, "正在生成组会汇报…"),
}


def _get_secret_api_key() -> str:
    """Read DeepSeek key from Streamlit Secrets if deployed online.

    Streamlit Cloud Secrets example:
        DEEPSEEK_API_KEY="sk-..."
    """
    try:
        return str(st.secrets.get("DEEPSEEK_API_KEY", "")).strip()
    except Exception:
        return ""


def _safe_filename(name: str) -> str:
    stem = Path(name).stem
    stem = re.sub(r"[\\/:*?\"<>|\r\n\t]+", "_", stem).strip(" ._")
    return stem or f"paper_{int(time.time())}"


def _find_latest_result_dir(before_ts: float) -> Path | None:
    candidates = []
    if not OUTPUT_DIR.exists():
        return None
    for p in OUTPUT_DIR.iterdir():
        try:
            if p.is_dir() and p.stat().st_mtime >= before_ts - 2:
                candidates.append(p)
        except Exception:
            continue
    if not candidates:
        dirs = [p for p in OUTPUT_DIR.iterdir() if p.is_dir()]
        candidates = dirs
    return max(candidates, key=lambda p: p.stat().st_mtime) if candidates else None


def _result_files(result_dir: Path | None) -> list[Path]:
    if not result_dir or not result_dir.exists():
        return []
    files = []
    for ext in ("*.docx", "*.xlsx"):
        files.extend(result_dir.glob(ext))
    return sorted(files, key=lambda p: p.stat().st_mtime, reverse=True)


def _mime_for_file(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    if suffix == ".xlsx":
        return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    if suffix == ".zip":
        return "application/zip"
    return "application/octet-stream"


def _zip_result_dir(result_dir: Path | None) -> Path | None:
    """Zip the result directory so online users can download all outputs at once."""
    if not result_dir or not result_dir.exists():
        return None

    zip_dir = OUTPUT_DIR / "_download_zips"
    zip_dir.mkdir(parents=True, exist_ok=True)

    zip_name = f"{result_dir.name}_全部结果.zip"
    zip_path = zip_dir / zip_name

    # Rebuild each time to avoid stale files.
    if zip_path.exists():
        zip_path.unlink()

    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for p in sorted(result_dir.rglob("*")):
            if p.is_file():
                zf.write(p, p.relative_to(result_dir))

    return zip_path


def _update_progress(line: str, progress_bar, current_value: int) -> int:
    m = re.search(r"\[(\d)/6\]", line)
    if m:
        step = int(m.group(1))
        value, label = PROGRESS_STEPS.get(step, (current_value, "正在生成…"))
        progress_bar.progress(value, text=label)
        return value
    if "Length outside target range" in line:
        progress_bar.progress(62, text="正在按所选字数扩写/压缩阅读笔记…")
        return 62
    if "Estimated reading-note length" in line:
        progress_bar.progress(58, text="正在校验阅读笔记字数…")
        return 58
    if "Filling reading note template" in line:
        progress_bar.progress(78, text="正在生成阅读笔记 Word…")
        return 78
    if "Output saved" in line:
        progress_bar.progress(97, text="正在整理输出文件…")
        return 97
    return current_value


def _cleanup_old_uploads(max_age_hours: int = 24) -> None:
    """Best-effort cleanup for online deployment temporary uploads and zips."""
    now = time.time()
    max_age = max_age_hours * 3600
    targets = [
        PAPERS_DIR / "_web_uploads",
        OUTPUT_DIR / "_download_zips",
    ]
    for folder in targets:
        if not folder.exists():
            continue
        for p in folder.rglob("*"):
            try:
                if p.is_file() and now - p.stat().st_mtime > max_age:
                    p.unlink()
            except Exception:
                pass


st.set_page_config(
    page_title="Paper Reading Agent",
    page_icon="📄",
    layout="centered",
)

st.markdown(
    """
<style>
.block-container {max-width: 920px; padding-top: 2rem;}
.pra-title {font-size: 2.0rem; font-weight: 800; margin-bottom: .2rem;}
.pra-subtitle {color: #666; margin-bottom: 1.2rem;}
.small-note {font-size: .92rem; color: #666;}
</style>
""",
    unsafe_allow_html=True,
)

_cleanup_old_uploads()

st.session_state.setdefault("last_result_dir", "")
st.session_state.setdefault("last_result_files", [])
st.session_state.setdefault("last_result_zip", "")
st.session_state.setdefault("last_log_text", "")
st.session_state.setdefault("api_key_session", "")

st.markdown('<div class="pra-title">Paper Reading Agent</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="pra-subtitle">上传论文 PDF，在线生成阅读笔记和可选组会汇报。生成完成后请用页面下方按钮下载结果。</div>',
    unsafe_allow_html=True,
)

secret_key = _get_secret_api_key()

with st.container(border=True):
    st.subheader("API 设置")

    if secret_key:
        st.success("已从部署环境 Secrets 读取 DeepSeek API Key。")
        st.caption("线上部署建议使用 Secrets，不要把 API Key 写进代码或上传到仓库。")
        api_key = secret_key
    else:
        api_key = st.text_input(
            "DeepSeek API Key",
            value=st.session_state.get("api_key_session", ""),
            type="password",
            placeholder="粘贴 sk-...",
            help="部署到公网时，建议在 Streamlit Secrets 中配置 DEEPSEEK_API_KEY；没有配置时可在这里临时输入。",
        )
        st.session_state["api_key_session"] = api_key
        st.caption("当前 API Key 只保存在本次浏览器会话中，不会写入服务器文件。")

with st.container(border=True):
    st.subheader("生成设置")
    uploaded_pdf = st.file_uploader("上传论文 PDF", type=["pdf"])
    reader = st.text_input("阅读人", value="")

    length_label = st.radio(
        "阅读笔记字数",
        list(LENGTH_OPTIONS.keys()),
        index=1,
        horizontal=False,
    )
    mode = LENGTH_OPTIONS.get(length_label, "standard")
    custom_words = 3500
    if mode == "custom":
        custom_words = st.number_input(
            "目标字数",
            min_value=1200,
            max_value=9000,
            value=3500,
            step=100,
            help="自定义字数允许约 ±15% 浮动，但最终范围不会低于 1200 或高于 9000 字。",
        )

    st.markdown("**需要输出什么**")
    col_a, col_b, col_c = st.columns(3)
    with col_a:
        st.checkbox("阅读笔记（必选）", value=True, disabled=True)
    with col_b:
        need_images = st.checkbox("在阅读笔记中插入图片", value=True)
    with col_c:
        need_report = st.checkbox("组会汇报", value=True)

    start = st.button("开始生成", type="primary", use_container_width=True)

if start:
    if not api_key.strip():
        st.error("请先输入 DeepSeek API Key，或在部署环境 Secrets 中配置 DEEPSEEK_API_KEY。")
        st.stop()
    if uploaded_pdf is None:
        st.error("请先上传 PDF。")
        st.stop()

    upload_dir = PAPERS_DIR / "_web_uploads"
    upload_dir.mkdir(parents=True, exist_ok=True)

    # Include milliseconds to reduce collisions in online multi-user use.
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    pdf_name = f"{stamp}_{_safe_filename(uploaded_pdf.name)}.pdf"
    pdf_path = upload_dir / pdf_name
    pdf_path.write_bytes(uploaded_pdf.getbuffer())

    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONPATH"] = str(ROOT) + os.pathsep + env.get("PYTHONPATH", "")
    env["DEEPSEEK_API_KEY"] = api_key.strip()
    env["LLM_PROVIDER"] = "deepseek"
    env["LLM_MODEL"] = "deepseek-chat"
    env["PRA_NOTE_LENGTH_MODE"] = mode
    env["PRA_NOTE_CUSTOM_WORDS"] = str(int(custom_words)) if mode == "custom" else ""

    cmd = [
        sys.executable,
        "-m",
        "src.main_wordcount",
        "--input",
        str(pdf_path),
        "--provider",
        "deepseek",
        "--model",
        "deepseek-chat",
        "--length-mode",
        mode,
    ]
    if mode == "custom":
        cmd.extend(["--custom-words", str(int(custom_words))])
    if reader.strip():
        cmd.extend(["--reader", reader.strip()])
    if not need_images:
        cmd.append("--no-images")
    if not need_report:
        cmd.append("--no-report")

    before_ts = time.time()
    st.info("正在生成，请不要关闭页面。生成完成后会出现下载按钮。")
    progress_bar = st.progress(5, text="已接收 PDF，准备启动生成流程…")
    log_box = st.empty()

    logs: list[str] = []
    try:
        proc = subprocess.Popen(
            cmd,
            cwd=str(ROOT),
            env=env,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            bufsize=1,
        )
        progress_value = 5
        assert proc.stdout is not None
        for line in proc.stdout:
            clean = line.rstrip()
            logs.append(clean)
            progress_value = _update_progress(clean, progress_bar, progress_value)
            log_box.code("\n".join(logs[-80:]), language="text")
        return_code = proc.wait()
    except Exception as exc:
        st.session_state["last_log_text"] = "\n".join(logs)
        st.error(f"启动失败：{exc}")
        st.stop()

    log_text = "\n".join(logs)
    st.session_state["last_log_text"] = log_text

    if return_code != 0:
        progress_bar.progress(100, text="生成失败。")
        st.error("生成失败。请查看上方日志。")
        st.download_button(
            "下载错误日志",
            data=log_text.encode("utf-8"),
            file_name="generation_log.txt",
            mime="text/plain",
            use_container_width=True,
        )
        st.stop()

    result_dir = _find_latest_result_dir(before_ts)
    files = _result_files(result_dir)
    zip_path = _zip_result_dir(result_dir)

    st.session_state["last_result_dir"] = str(result_dir) if result_dir else ""
    st.session_state["last_result_files"] = [str(f) for f in files]
    st.session_state["last_result_zip"] = str(zip_path) if zip_path else ""

    progress_bar.progress(100, text="生成完成。")
    st.success("生成完成。请在下方下载结果。")


with st.container(border=True):
    st.subheader("下载结果")

    last_dir_raw = st.session_state.get("last_result_dir", "")
    last_files_raw = st.session_state.get("last_result_files", []) or []
    last_zip_raw = st.session_state.get("last_result_zip", "")
    last_log_text = st.session_state.get("last_log_text", "")

    last_dir = Path(last_dir_raw) if last_dir_raw else None
    last_files = [Path(p) for p in last_files_raw if Path(p).exists()]
    last_zip = Path(last_zip_raw) if last_zip_raw and Path(last_zip_raw).exists() else None

    if not last_files and not last_zip:
        st.caption("生成完成后，这里会显示 Word / ZIP 下载按钮。")

    if last_dir:
        st.caption(f"服务器临时结果目录：{last_dir.name}")

    if last_zip:
        st.download_button(
            "下载本次全部结果（ZIP）",
            data=last_zip.read_bytes(),
            file_name=last_zip.name,
            mime="application/zip",
            use_container_width=True,
            key=f"download_zip_{last_zip.name}_{last_zip.stat().st_mtime_ns}",
        )

    for f in last_files:
        st.download_button(
            f"下载 {f.name}",
            data=f.read_bytes(),
            file_name=f.name,
            mime=_mime_for_file(f),
            use_container_width=True,
            key=f"download_file_{f.name}_{f.stat().st_mtime_ns}",
        )

    if last_log_text:
        with st.expander("查看 / 下载本次运行日志"):
            st.code(last_log_text[-12000:], language="text")
            st.download_button(
                "下载运行日志",
                data=last_log_text.encode("utf-8"),
                file_name="generation_log.txt",
                mime="text/plain",
                use_container_width=True,
                key="download_last_log",
            )
