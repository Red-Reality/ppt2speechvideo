# PPT Auto Presentation

一个本地化的 PPT 自动演讲项目：你需要首先做好ppt，并在备注一栏下写好每一页要讲的内容
- 提取 `.pptx` 每页备注
- 将备注润色成更像人讲出来的口语稿
- 调用 TTS 生成逐页旁白
- 自动把旁白嵌回 PPT
- 通过 PowerPoint 导出最终演讲视频

## 功能

- 支持从 PowerPoint 备注中提取讲稿
- 支持把润色后的讲稿回写到新的 PPT
- 支持多种 TTS 引擎
  - Windows 本地语音 `sapi`
  - OpenAI TTS `openai`
  - 豆包语音合成大模型 `doubao`
- 支持按页自动设置切页时间
- 支持自动导出 MP4 视频

## 项目结构

```text
.
├─ scripts/
│  ├─ ppt_notes.py
│  ├─ rewrite_notes_with_openai.py
│  ├─ generate_audio.py
│  ├─ export_ppt_video.ps1
│  ├─ run_pipeline.ps1
│  └─ synthesize_sapi.ps1
├─ data/
│  ├─ raw_notes.json
│  ├─ polished_notes.json
│  ├─ polished_notes_4min.json
│  └─ polished_notes_5min.json
├─ build/
└─ output/
```

## 环境要求

- Windows
- Microsoft PowerPoint
- Python 3.8+
- PowerShell

## 安装

当前项目没有额外的 Python 包依赖，直接使用系统 Python 即可。

## 凭据配置

不要把密钥写进代码或提交到仓库。使用环境变量。

### OpenAI

当前会话临时设置：

```powershell
$env:OPENAI_API_KEY="your-openai-key"
```

### 豆包

当前会话临时设置：

```powershell
$env:DOUBAO_TTS_APP_ID="your-app-id"
$env:DOUBAO_TTS_ACCESS_TOKEN="your-access-token"
```

## 使用方式

### 1. 提取备注

```powershell
python .\scripts\ppt_notes.py extract `
  --input ".\your_presentation.pptx" `
  --output ".\data\raw_notes.json"
```

### 2. 准备讲稿

你可以手动编辑 `data/raw_notes.json` 生成润色稿，也可以用已有脚本调用 OpenAI：

```powershell
python .\scripts\rewrite_notes_with_openai.py `
  --input ".\data\raw_notes.json" `
  --output ".\data\polished_notes.json"
```

### 3. 生成旁白

#### Windows 本地语音

```powershell
python .\scripts\generate_audio.py `
  --input ".\data\polished_notes.json" `
  --output-dir ".\build\audio" `
  --manifest ".\build\audio_manifest.json" `
  --engine sapi `
  --voice "Microsoft Huihui Desktop"
```

#### OpenAI TTS

```powershell
python .\scripts\generate_audio.py `
  --input ".\data\polished_notes.json" `
  --output-dir ".\build\audio" `
  --manifest ".\build\audio_manifest.json" `
  --engine openai `
  --model gpt-4o-mini-tts `
  --voice alloy
```

#### 豆包语音合成大模型

```powershell
python .\scripts\generate_audio.py `
  --input ".\data\polished_notes.json" `
  --output-dir ".\build\audio" `
  --manifest ".\build\audio_manifest.json" `
  --engine doubao `
  --voice zh_male_m191_uranus_bigtts `
  --doubao-resource-id seed-tts-2.0 `
  --speed-ratio 1.0
```

### 4. 导出视频

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\export_ppt_video.ps1 `
  -SourcePpt ".\build\presentation_polished_notes.pptx" `
  -AudioManifest ".\build\audio_manifest.json" `
  -WorkingPpt ".\build\presentation_video_working.pptx" `
  -OutputVideo ".\output\presentation_video.mp4"
```

### 5. 一键运行

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\run_pipeline.ps1 `
  -InputPpt ".\your_presentation.pptx" `
  -PolishedNotesJson ".\data\polished_notes.json" `
  -TtsEngine doubao `
  -Voice zh_male_m191_uranus_bigtts
```
