param(
    [string]$InputPpt = "",
    [string]$RawNotesJson = "data/raw_notes.json",
    [string]$PolishedNotesJson = "data/polished_notes.json",
    [string]$PolishedPpt = "build/presentation_polished_notes.pptx",
    [string]$WorkingPpt = "build/presentation_video_working.pptx",
    [string]$AudioDir = "build/audio",
    [string]$AudioManifest = "build/audio_manifest.json",
    [string]$VideoOutput = "output/presentation_video.mp4",
    [ValidateSet("sapi", "openai", "doubao")]
    [string]$TtsEngine = "sapi",
    [string]$Voice = "Microsoft Huihui Desktop",
    [int]$Rate = 0,
    [double]$SpeedRatio = 1.0,
    [string]$ChatModel = "gpt-4.1-mini",
    [string]$TtsModel = "gpt-4o-mini-tts",
    [switch]$AutoRewriteWithOpenAI
)

$ErrorActionPreference = "Stop"

function Invoke-Step {
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$Command
    )

    & $Command[0] $Command[1..($Command.Length - 1)]
    if ($LASTEXITCODE -ne 0) {
        throw "Command failed: $($Command -join ' ')"
    }
}

if (-not $InputPpt) {
    $candidate = Get-ChildItem -LiteralPath . -Filter *.pptx |
        Where-Object { -not $_.Name.StartsWith('~$') } |
        Select-Object -First 1
    if (-not $candidate) {
        throw "No PPTX file was found in the current directory."
    }
    $InputPpt = $candidate.FullName
}

Invoke-Step -Command @(
    "python", "scripts/ppt_notes.py", "extract",
    "--input", $InputPpt,
    "--output", $RawNotesJson
)

if ($AutoRewriteWithOpenAI) {
    Invoke-Step -Command @(
        "python", "scripts/rewrite_notes_with_openai.py",
        "--input", $RawNotesJson,
        "--output", $PolishedNotesJson,
        "--model", $ChatModel
    )
}

Invoke-Step -Command @(
    "python", "scripts/ppt_notes.py", "apply",
    "--input", $InputPpt,
    "--rewrites", $PolishedNotesJson,
    "--output", $PolishedPpt
)

Invoke-Step -Command @(
    "python", "scripts/generate_audio.py",
    "--input", $PolishedNotesJson,
    "--output-dir", $AudioDir,
    "--manifest", $AudioManifest,
    "--engine", $TtsEngine,
    "--voice", $Voice,
    "--rate", $Rate,
    "--speed-ratio", $SpeedRatio,
    "--model", $TtsModel
)

Invoke-Step -Command @(
    "powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", "scripts/export_ppt_video.ps1",
    "-SourcePpt", $PolishedPpt,
    "-AudioManifest", $AudioManifest,
    "-WorkingPpt", $WorkingPpt,
    "-OutputVideo", $VideoOutput
)
