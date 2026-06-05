---
name: video-to-text
description: >
  视频/音频转文字，含智能纠错和翻译。当用户需要将视频或音频文件转成文字稿、会议录音转文字、
  视频字幕提取、英文视频翻译成中文、课程视频做笔记、批量处理视频文件夹时使用此skill。
  触发词包括：视频转文字、音频转文字、提取视频字幕、视频翻译、会议记录转写、whisper转写。
---

# 视频转文字 Skill

## 流水线

视频文件 → ffmpeg提取音频 → faster-whisper语音识别 → DeepSeek API智能纠错/翻译 → Word文档(.docx)

## 首次使用

用户机器上必须先完成初始化。按顺序执行 `scripts/setup.py`：

```bash
python scripts/setup.py
```

setup.py 会：
1. 检查 ffmpeg 是否安装，没装的话提示安装方式
2. 安装 Python 依赖：`faster-whisper`, `python-docx`, `rich`, `openai`, `python-dotenv`
3. 检查 NVIDIA GPU / CUDA 环境
4. 创建 `.env` 模板（需用户填入 DeepSeek API key）
5. 首次运行时会自动从 HuggingFace 下载 whisper 模型（约 3GB）

如果用户在国内，会自动使用 `https://hf-mirror.com` 镜像下载模型。

## 使用方式

```bash
# 单个视频
python scripts/transcribe.py "视频文件.mp4"

# 整个文件夹（自动扫描所有视频，3线程并行）
python scripts/transcribe.py "D:\课程文件夹"

# 自定义并行数和模型
python scripts/transcribe.py "D:\课程文件夹" --workers 5 --model small
```

**参数说明：**
- `path`：视频文件路径或包含视频的文件夹（必填）
- `--workers N`：并行处理线程数，默认 3（GPU 转写 + API 纠错互不阻塞）
- `--model MODEL`：whisper 模型大小，可选 tiny/base/small/medium/large，默认 medium
- `--skip-correct`：跳过纠错/翻译步骤

## 环境变量（.env 文件）

创建在 skill 根目录或用户项目目录：

```
DEEPSEEK_API_KEY=sk-xxx        # 必填，DeepSeek API key
HF_ENDPOINT=https://hf-mirror.com  # 国内用户建议设置
WHISPER_MODEL=medium            # 可选，默认 medium
```

## Windows 右键菜单集成

如果用户使用 Windows，运行 `scripts/sendto_setup.ps1` 可将工具添加到"发送到"菜单。
之后右键任意视频文件或文件夹 → 发送到 → 视频转文字 即可使用。

## 输出

每个视频生成一个 `.docx` 文件，保存在原视频同目录下：
- 文件名：`原视频文件名.docx`
- 标题：视频文件名
- 正文：段落分明，1.5倍行距
- 中文视频 → 智能纠错错别字
- 英文/其他语言视频 → 自动翻译成中文（遵循信达雅原则）

## 支持的视频格式

.mp4, .avi, .mov, .mkv, .flv, .wmv, .webm, .m4v, .ts

## 注意事项

- 需要 NVIDIA GPU + CUDA Toolkit 12.x 才能 GPU 加速，否则自动回退 CPU
- 国内用户需设置 `HF_ENDPOINT` 环境变量用镜像站下载模型
- DeepSeek API 按量计费，长篇视频费用约 0.1-0.5 元/小时
- 首次运行需下载 whisper 模型（medium 约 3GB），之后缓存无需重下
