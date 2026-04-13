param(
    [string]$InputJson = "data/openai_voice_test.json",
    [string]$OutputRoot = "build/openai_voice_test",
    [string]$Model = "gpt-4o-mini-tts",
    [string]$Instructions = "Speak in natural Mandarin Chinese, calm and professional, with smooth pacing, light warmth, and clear enunciation for a formal presentation."
)

$ErrorActionPreference = "Stop"

$voices = @("marin", "cedar", "alloy")

foreach ($voice in $voices) {
    $dir = Join-Path $OutputRoot $voice
    $manifest = Join-Path $OutputRoot "$voice.json"
    python .\scripts\generate_audio.py `
        --input $InputJson `
        --output-dir $dir `
        --manifest $manifest `
        --engine openai `
        --model $Model `
        --voice $voice `
        --instructions $Instructions

    if ($LASTEXITCODE -ne 0) {
        throw "Failed to generate sample for voice $voice"
    }
}
