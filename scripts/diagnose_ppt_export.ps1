param(
    [Parameter(Mandatory = $true)]
    [string]$SourcePpt,

    [string]$AudioPath = "",

    [int]$SlideNumber = 1,

    [Parameter(Mandatory = $true)]
    [string]$WorkingPpt,

    [Parameter(Mandatory = $true)]
    [string]$OutputVideo
)

$ErrorActionPreference = "Stop"

$resolvedSource = (Resolve-Path -LiteralPath $SourcePpt).Path
$resolvedWorkingPpt = [System.IO.Path]::GetFullPath($WorkingPpt)
$resolvedOutputVideo = [System.IO.Path]::GetFullPath($OutputVideo)
$workingDirectory = Split-Path -Parent $resolvedWorkingPpt
$outputDirectory = Split-Path -Parent $resolvedOutputVideo

if ($workingDirectory) {
    New-Item -ItemType Directory -Force -Path $workingDirectory | Out-Null
}
if ($outputDirectory) {
    New-Item -ItemType Directory -Force -Path $outputDirectory | Out-Null
}

Copy-Item -LiteralPath $resolvedSource -Destination $resolvedWorkingPpt -Force

$powerPoint = $null
$presentation = $null

try {
    Write-Output "step=open_app"
    $powerPoint = New-Object -ComObject PowerPoint.Application
    $powerPoint.Visible = -1

    Write-Output "step=open_presentation"
    $presentation = $powerPoint.Presentations.Open($resolvedWorkingPpt, $false, $false, $false)

    if ($AudioPath) {
        $resolvedAudioPath = [System.IO.Path]::GetFullPath($AudioPath)
        Write-Output "step=attach_audio path=$resolvedAudioPath"
        $slide = $presentation.Slides.Item($SlideNumber)
        $shape = $slide.Shapes.AddMediaObject2($resolvedAudioPath, $false, $true, 6, 6, 20, 20)
        $shape.Name = "CodexNarration_Diag"
        $shape.AnimationSettings.PlaySettings.PlayOnEntry = $true
        $shape.AnimationSettings.PlaySettings.HideWhileNotPlaying = $true
        $slide.SlideShowTransition.AdvanceOnTime = $true
        $slide.SlideShowTransition.AdvanceTime = 8
    }

    Write-Output "step=save"
    $presentation.Save()

    if (Test-Path -LiteralPath $resolvedOutputVideo) {
        Remove-Item -LiteralPath $resolvedOutputVideo -Force
    }

    Write-Output "step=create_video"
    $presentation.CreateVideo($resolvedOutputVideo, $true, 5, 1080, 30, 85)

    $deadline = (Get-Date).AddMinutes(10)
    while ((Get-Date) -lt $deadline) {
        $status = $presentation.CreateVideoStatus
        Write-Output "status=$status"
        if ($status -eq 3 -and (Test-Path -LiteralPath $resolvedOutputVideo)) {
            Write-Output "step=done"
            break
        }
        if ($status -eq 4) {
            throw "PowerPoint video export failed."
        }
        Start-Sleep -Seconds 2
    }
}
finally {
    if ($presentation -ne $null) {
        $presentation.Close()
    }
    if ($powerPoint -ne $null) {
        $powerPoint.Quit()
    }
}
