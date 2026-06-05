"""One-click setup for video-to-text skill.

Usage:
    python setup.py
"""

import os
import subprocess
import sys
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parent.parent


def check_ffmpeg():
    print("[1/4] 检查 ffmpeg...")
    try:
        subprocess.run(["ffmpeg", "-version"], capture_output=True, check=True)
        print("  OK: ffmpeg 已安装")
        return True
    except (subprocess.CalledProcessError, FileNotFoundError):
        print("  MISSING: ffmpeg 未安装")
        print("  安装方式：")
        print("    Windows: winget install ffmpeg")
        print("    或下载: https://ffmpeg.org/download.html")
        print("    Mac: brew install ffmpeg")
        print("    Linux: sudo apt install ffmpeg")
        return False


def install_python_deps():
    print("[2/4] 安装 Python 依赖...")
    deps = ["faster-whisper", "python-docx", "rich", "openai", "python-dotenv"]
    for dep in deps:
        print(f"  pip install {dep}...")
        subprocess.run(
            [sys.executable, "-m", "pip", "install", dep, "-q"],
            check=True,
        )
    print("  OK")


def check_cuda():
    print("[3/4] 检查 CUDA / GPU 环境...")
    try:
        result = subprocess.run(
            ["nvidia-smi", "--query-gpu=name,memory.total", "--format=csv,noheader"],
            capture_output=True, text=True,
        )
        if result.returncode == 0:
            gpu = result.stdout.strip()
            print(f"  GPU: {gpu}")
            # Check for CUDA DLLs from pip packages
            try:
                import site
                import ctypes
                found = False
                for d in site.getsitepackages():
                    nvidia_dir = os.path.join(d, "nvidia")
                    if os.path.isdir(nvidia_dir):
                        for pkg in os.listdir(nvidia_dir):
                            bin_dir = os.path.join(nvidia_dir, pkg, "bin")
                            dll = os.path.join(bin_dir, "cublas64_12.dll")
                            if os.path.isfile(dll):
                                try:
                                    ctypes.CDLL(dll)
                                except Exception:
                                    pass
                                found = True
                if not found:
                    print("  提示: 安装 CUDA DLL 以启用 GPU 加速:")
                    print("    pip install nvidia-cublas-cu12 nvidia-cuda-runtime-cu12")
                else:
                    print("  CUDA DLL: OK")
            except Exception:
                pass
            return True
    except FileNotFoundError:
        pass
    print("  GPU: 未检测到 NVIDIA GPU，将使用 CPU 模式")
    return False


def setup_env():
    print("[4/4] 创建 .env 模板...")
    env_path = SKILL_DIR / ".env"
    if env_path.exists():
        print(f"  .env 已存在，跳过")
    else:
        env_path.write_text(
            "DEEPSEEK_API_KEY=sk-your-key-here\n"
            "HF_ENDPOINT=https://hf-mirror.com\n"
            "WHISPER_MODEL=medium\n",
            encoding="utf-8",
        )
        print(f"  已创建: {env_path}")
        print("  请填入你的 DeepSeek API key")
        print("  获取地址: https://platform.deepseek.com")


def main():
    print("=" * 50)
    print("Video-to-Text Skill Setup")
    print("=" * 50)
    print()

    ok = check_ffmpeg()
    install_python_deps()
    check_cuda()
    setup_env()

    print()
    print("=" * 50)
    if not ok:
        print("请在继续前先安装 ffmpeg")
    else:
        print("初始化完成，可以开始使用")
    print("=" * 50)


if __name__ == "__main__":
    main()
