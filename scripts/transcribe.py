import argparse
import json
import os
import site
import subprocess
import sys
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from threading import Lock

from docx import Document
from docx.shared import Pt, Cm
from dotenv import load_dotenv
from openai import OpenAI
from rich.console import Console
from rich.progress import (
    Progress,
    SpinnerColumn,
    BarColumn,
    TextColumn,
    TimeElapsedColumn,
    TimeRemainingColumn,
)
from rich.panel import Panel
from rich.table import Table

console = Console()

# Load .env from multiple possible locations
_skill_root = Path(__file__).resolve().parent.parent  # video-to-text/
for _env_dir in [Path.cwd(), _skill_root, Path.home()]:
    _env_path = _env_dir / ".env"
    if _env_path.exists():
        load_dotenv(_env_path)
        break

# Add nvidia CUDA DLLs to PATH (for GPU acceleration)
_paths = []
for _d in site.getsitepackages():
    _nd = os.path.join(_d, "nvidia")
    if os.path.isdir(_nd):
        for _pkg in os.listdir(_nd):
            _bd = os.path.join(_nd, _pkg, "bin")
            if os.path.isdir(_bd):
                _paths.append(_bd)
                try:
                    os.add_dll_directory(_bd)
                except Exception:
                    pass
if _paths:
    os.environ["PATH"] = os.pathsep.join(_paths) + os.pathsep + os.environ.get("PATH", "")

DEEPSEEK_API_KEY = os.getenv("DEEPSEEK_API_KEY")
WHISPER_MODEL = os.getenv("WHISPER_MODEL", "medium")
HF_ENDPOINT = os.getenv("HF_ENDPOINT", "")

if HF_ENDPOINT:
    os.environ["HF_ENDPOINT"] = HF_ENDPOINT

CORRECT_PROMPT = """你是专业文字校对兼内容整理。用简体中文回复。

规则：
1. 只改错别字、同音错字、漏字多字、标点错误
2. 根据上下文判断正确用字（例："他在公圆散步" → "他在公园散步"）
3. 根据内容逻辑，在话题明显转换处插入 ## 小标题，标题不超过15字，简洁概括该段主旨
4. 只在自然的话题分界处加标题，不强插。连贯的单一话题可以不加标题
5. 不要润色文风、不要调整句式、不要删减内容
6. 不要加任何解释，直接输出整理后的全文

原文：
{text}"""

TRANSLATE_PROMPT = """你是资深翻译专家。将以下英文内容翻译成简体中文，遵循"信达雅"原则。

信（准确）：
- 忠于原文含义，不增不减不扭曲
- 专业术语用业界标准译法（如 prompt → 提示词，fine-tuning → 微调）
- 结合上下文修正语音识别可能产生的错词，确保术语一致

达（通顺）：
- 中文表达自然流畅，符合中文表达习惯
- 英文长句拆成中文短句，被动语态转主动
- 口语化内容译为自然的中文口语，书面语保持书面感

雅（得体）：
- 根据说话人的身份和场景匹配恰当的中文语域
- 课堂讲授风格 → 清晰流畅的教学口吻
- 技术讨论 → 专业精准但不僵硬
- 生活化举例 → 接地气、有画面感

内容整理：
- 翻译完成后，在话题明显转换处插入 ## 中文小标题（不超过15字）
- 只在自然的话题分界处加标题，不强插
- 不要加任何解释，直接输出翻译并整理后的中文全文。

原文：
{text}"""


def _set_run_font(run, font_name: str, size: Pt):
    """Set Latin and East Asian font on a run."""
    run.font.name = font_name
    run.font.size = size
    # Set East Asian font via XML for proper CJK rendering
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)


def save_as_docx(text: str, output_path: Path, title: str) -> None:
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(2.54)
        section.right_margin = Cm(2.54)

    # Document title (Heading 1)
    h = doc.add_heading(title, level=1)
    for run in h.runs:
        _set_run_font(run, 'Microsoft YaHei', Pt(18))

    # Parse body content
    for line in text.split("\n"):
        line = line.strip()
        if not line:
            continue

        if line.startswith("### "):
            h = doc.add_heading(line[4:], level=3)
            for run in h.runs:
                _set_run_font(run, 'Microsoft YaHei', Pt(13))
        elif line.startswith("## "):
            h = doc.add_heading(line[3:], level=2)
            for run in h.runs:
                _set_run_font(run, 'Microsoft YaHei', Pt(15))
        elif line.startswith("# "):
            h = doc.add_heading(line[2:], level=1)
            for run in h.runs:
                _set_run_font(run, 'Microsoft YaHei', Pt(18))
        else:
            p = doc.add_paragraph(line)
            pf = p.paragraph_format
            pf.space_after = Pt(6)
            pf.line_spacing = 1.5
            for run in p.runs:
                _set_run_font(run, 'Microsoft YaHei', Pt(11))

    doc.save(str(output_path))


def extract_audio(video_path: str, audio_path: str) -> None:
    cmd = [
        "ffmpeg", "-y",
        "-i", video_path,
        "-vn",
        "-acodec", "pcm_s16le",
        "-ar", "16000",
        "-ac", "1",
        audio_path,
    ]
    result = subprocess.run(cmd, capture_output=True)
    if result.returncode != 0:
        stderr = result.stderr.decode("utf-8", errors="replace").strip()
        console.print(f"[red]ffmpeg 错误:[/red]")
        console.print(stderr[-500:])
        raise subprocess.CalledProcessError(result.returncode, cmd)


def transcribe(audio_path: str, progress=None, task_id=None) -> tuple[str, str]:
    import ctypes
    for _p in _paths:
        try:
            ctypes.CDLL(os.path.join(_p, "cublas64_12.dll"))
        except Exception:
            pass

    from faster_whisper import WhisperModel

    model_size = os.environ.get("WHISPER_MODEL", WHISPER_MODEL)
    model = WhisperModel(model_size, device="auto", compute_type="auto")
    segments, info = model.transcribe(audio_path, beam_size=5)
    lang = info.language
    duration = info.duration

    text_parts = []
    for seg in segments:
        text_parts.append(seg.text)
        if progress is not None:
            pct = min(seg.end / duration, 1.0) if duration else 0
            progress.update(task_id, completed=pct * 100)

    return "".join(text_parts), lang


def correct_text(raw: str, lang: str, progress=None, task_id=None) -> tuple[str, bool]:
    if not DEEPSEEK_API_KEY or DEEPSEEK_API_KEY.startswith("your-"):
        return raw, False

    is_zh = lang.startswith("zh")
    prompt = CORRECT_PROMPT if is_zh else TRANSLATE_PROMPT

    client = OpenAI(
        api_key=DEEPSEEK_API_KEY,
        base_url="https://api.deepseek.com",
    )

    chunks = _split_chunks(raw, max_chars=3000)
    total = len(chunks)

    result = []
    for i, chunk in enumerate(chunks):
        for attempt in range(5):
            try:
                resp = client.chat.completions.create(
                    model="deepseek-chat",
                    messages=[{"role": "user", "content": prompt.format(text=chunk)}],
                    temperature=0.1,
                )
                result.append(resp.choices[0].message.content)
                break
            except Exception as e:
                if attempt < 4:
                    wait = 2 ** attempt
                    time.sleep(wait)
                else:
                    raise e
        if progress is not None:
            progress.update(task_id, completed=(i + 1) / total * 100)

    return "".join(result), is_zh


def _split_chunks(text: str, max_chars: int) -> list[str]:
    paras = text.split("\n")
    chunks = []
    buf = ""
    for p in paras:
        if len(buf) + len(p) < max_chars:
            buf += p + "\n"
        else:
            if buf:
                chunks.append(buf.strip())
            buf = p + "\n"
    if buf.strip():
        chunks.append(buf.strip())
    return chunks or [text]


VIDEO_EXTENSIONS = {".mp4", ".avi", ".mov", ".mkv", ".flv", ".wmv", ".webm", ".m4v", ".ts"}


def process_one(video_path: Path, skip_correct: bool, show_progress: bool = True) -> tuple[Path, str, str]:
    """Process a single video file, return (output_path, final_text, lang)."""
    video_name = video_path.stem
    output_path = video_path.with_suffix(".docx")

    with tempfile.TemporaryDirectory() as tmpdir:
        audio_path = os.path.join(tmpdir, "audio.wav")

        extract_audio(str(video_path), audio_path)

        if show_progress:
            console.print("[bold cyan][OK][/bold cyan] 音频提取完成")
            console.print()

        if show_progress:
            with Progress(
                TextColumn("[bold cyan]语音转文字[/bold cyan]"),
                BarColumn(bar_width=40),
                TextColumn("[progress.percentage]{task.percentage:3.0f}%"),
                TimeElapsedColumn(),
                TimeRemainingColumn(),
            ) as p:
                task = p.add_task("transcribe", total=100)
                raw_text, lang = transcribe(audio_path, p, task)
        else:
            raw_text, lang = transcribe(audio_path, None, None)

        lang_label = "中文" if lang.startswith("zh") else lang.upper()
        if show_progress:
            console.print(f"[bold cyan][OK][/bold cyan] 语音转文字完成  |  语言: [yellow]{lang_label}[/yellow]  |  字数: {len(raw_text)}")
            console.print()

        final_text = raw_text
        if skip_correct:
            if show_progress:
                console.print("[dim]跳过纠错/翻译[/dim]")
        elif not DEEPSEEK_API_KEY or DEEPSEEK_API_KEY.startswith("your-"):
            if show_progress:
                console.print("[dim]未设置 API Key，跳过纠错/翻译[/dim]")
        else:
            step_label = "智能纠错" if lang.startswith("zh") else "英译中"
            if show_progress:
                with Progress(
                    TextColumn(f"[bold cyan]{step_label}[/bold cyan]"),
                    BarColumn(bar_width=40),
                    TextColumn("[progress.percentage]{task.percentage:3.0f}%"),
                    TimeElapsedColumn(),
                ) as p:
                    task = p.add_task("correct", total=100)
                    final_text, is_zh = correct_text(raw_text, lang, p, task)
                console.print(f"[bold cyan][OK][/bold cyan] {step_label}完成  |  字数: {len(final_text)}")
            else:
                final_text, is_zh = correct_text(raw_text, lang, None, None)

    save_as_docx(final_text, output_path, video_name)
    return output_path, final_text, lang_label


_print_lock = Lock()


def _process_with_log(video_path: Path, idx: int, total: int, skip_correct: bool) -> dict:
    """Wrapper for parallel processing with thread-safe logging."""
    with _print_lock:
        console.rule(f"[bold yellow]{idx}/{total}[/bold yellow] [bold]{video_path.name}[/bold]")

    try:
        output_path, final_text, lang_label = process_one(video_path, skip_correct, show_progress=False)
        with _print_lock:
            console.print(f"[green]OK {idx}/{total}: {output_path.name}[/green]  |  {lang_label}  |  {len(final_text)} 字")
        return {"ok": True, "name": video_path.name, "output": output_path}
    except Exception as e:
        with _print_lock:
            console.print(f"[red]FAIL {idx}/{total}: {video_path.name}[/red]  |  {e}")
        return {"ok": False, "name": video_path.name, "error": str(e)}


def main():
    parser = argparse.ArgumentParser(description="视频转文字（带智能纠错）")
    parser.add_argument("path", help="视频文件路径或包含视频的文件夹路径")
    parser.add_argument("--skip-correct", action="store_true", help="跳过纠错")
    parser.add_argument("--workers", type=int, default=3, help="并行处理数量 (默认 3)")
    parser.add_argument("--model", type=str, default=None, help=f"Whisper 模型 (默认 {WHISPER_MODEL})")
    args = parser.parse_args()

    if args.model:
        os.environ["WHISPER_MODEL"] = args.model

    input_path = Path(args.path)
    if not input_path.exists():
        console.print(f"[red]路径不存在: {input_path}[/red]")
        sys.exit(1)

    # Collect video files
    if input_path.is_dir():
        videos = sorted(
            [f for f in input_path.iterdir()
             if f.suffix.lower() in VIDEO_EXTENSIONS and f.is_file()],
            key=lambda f: f.name,
        )
        if not videos:
            console.print(f"[red]文件夹内没有视频文件[/red]")
            sys.exit(1)
    else:
        videos = [input_path]

    total = len(videos)
    workers = min(args.workers, total)

    console.print()
    console.print(Panel.fit(
        f"[bold]视频转文字[/bold]\n"
        f"[dim]{input_path.name}[/dim]\n"
        f"[yellow]{total} 个视频[/yellow]  |  [cyan]{workers} 线程并行[/cyan]  |  [dim]模型: {args.model or WHISPER_MODEL}[/dim]",
        border_style="cyan",
    ))

    ok_count = 0
    fail_count = 0

    if workers <= 1 or total == 1:
        for idx, video_path in enumerate(videos, 1):
            result = _process_with_log(video_path, idx, total, args.skip_correct)
            if result["ok"]:
                ok_count += 1
            else:
                fail_count += 1
    else:
        with ThreadPoolExecutor(max_workers=workers) as executor:
            futures = {
                executor.submit(_process_with_log, v, i, total, args.skip_correct): v
                for i, v in enumerate(videos, 1)
            }
            for future in as_completed(futures):
                result = future.result()
                if result["ok"]:
                    ok_count += 1
                else:
                    fail_count += 1

    # Finish
    console.print()
    console.print(Panel.fit(
        f"[bold green]完成[/bold green]  "
        f"[green]成功: {ok_count}[/green]  |  "
        f"{f'[red]失败: {fail_count}[/red]  |  ' if fail_count else ''}"
        f"共 {total} 个",
        border_style="green",
    ))


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        console.print()
        console.print(f"[bold red]错误: {e}[/bold red]")
        import traceback
        traceback.print_exc()
    finally:
        console.print()
        console.print("[dim]按 Enter 键关闭...[/dim]")
        input()
