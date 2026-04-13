param(
    [Parameter(Mandatory = $true)]
    [string]$TextFile,

    [Parameter(Mandatory = $true)]
    [string]$OutputFile,

    [string]$Voice = "Microsoft Huihui Desktop",
    [int]$Rate = 0
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Speech

$text = Get-Content -LiteralPath $TextFile -Raw -Encoding UTF8
$outputDirectory = Split-Path -Parent $OutputFile
if ($outputDirectory) {
    New-Item -ItemType Directory -Force -Path $outputDirectory | Out-Null
}

$synth = New-Object System.Speech.Synthesis.SpeechSynthesizer
$availableVoices = $synth.GetInstalledVoices() | ForEach-Object { $_.VoiceInfo.Name }
if ($availableVoices -contains $Voice) {
    $synth.SelectVoice($Voice)
}
$synth.Rate = $Rate
$synth.SetOutputToWaveFile($OutputFile)
$synth.Speak($text)
$synth.Dispose()
