param(
    [Parameter(Mandatory = $true)]
    [string]$SourcePpt,

    [Parameter(Mandatory = $true)]
    [string]$AudioManifest,

    [Parameter(Mandatory = $true)]
    [string]$WorkingPpt,

    [Parameter(Mandatory = $true)]
    [string]$OutputVideo,

    [double]$TailPaddingSeconds = 0.6,
    [int]$BatchSaveEvery = 10,
    [int]$Resolution = 1080,
    [int]$FramesPerSecond = 30,
    [int]$Quality = 85
)

$ErrorActionPreference = "Stop"

function Remove-GeneratedNarrationShapes {
    param([object]$Slide)

    for ($index = $Slide.Shapes.Count; $index -ge 1; $index--) {
        $shape = $Slide.Shapes.Item($index)
        if ($shape.Name -like "CodexNarration_*") {
            $shape.Delete()
        }
    }
}

function Wait-ForVideoExport {
    param([object]$Presentation, [string]$TargetPath)

    $deadline = (Get-Date).AddMinutes(30)
    while ((Get-Date) -lt $deadline) {
        $status = $Presentation.CreateVideoStatus
        if ($status -eq 3 -and (Test-Path -LiteralPath $TargetPath)) {
            return
        }
        if ($status -eq 4) {
            throw "PowerPoint video export failed."
        }
        Start-Sleep -Seconds 2
    }
    throw "Timed out while waiting for PowerPoint to finish exporting the video."
}

function Reopen-Presentation {
    param(
        [Parameter(Mandatory = $true)]
        [object]$PowerPoint,

        [Parameter(Mandatory = $true)]
        [AllowNull()]
        [object]$Presentation,

        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if ($Presentation -ne $null) {
        $Presentation.Close()
    }
    return $PowerPoint.Presentations.Open($Path, $false, $false, $false)
}

$resolvedSource = (Resolve-Path -LiteralPath $SourcePpt).Path
$resolvedManifest = (Resolve-Path -LiteralPath $AudioManifest).Path
$workingDirectory = Split-Path -Parent $WorkingPpt
$videoDirectory = Split-Path -Parent $OutputVideo

if ($workingDirectory) {
    New-Item -ItemType Directory -Force -Path $workingDirectory | Out-Null
}
if ($videoDirectory) {
    New-Item -ItemType Directory -Force -Path $videoDirectory | Out-Null
}

$resolvedWorkingPpt = [System.IO.Path]::GetFullPath($WorkingPpt)
$resolvedOutputVideo = [System.IO.Path]::GetFullPath($OutputVideo)

Copy-Item -LiteralPath $resolvedSource -Destination $resolvedWorkingPpt -Force
$manifest = Get-Content -LiteralPath $resolvedManifest -Raw -Encoding UTF8 | ConvertFrom-Json

$powerPoint = $null
$presentation = $null

try {
    $powerPoint = New-Object -ComObject PowerPoint.Application
    $powerPoint.Visible = -1
    $presentation = $powerPoint.Presentations.Open($resolvedWorkingPpt, $false, $false, $false)
    $entryCount = @($manifest).Count
    $processedCount = 0

    foreach ($entry in $manifest) {
        $slideNumber = [int]$entry.slide_number
        $duration = [double]$entry.duration_seconds + $TailPaddingSeconds
        Write-Output "slide=$slideNumber step=prepare"
        $slide = $presentation.Slides.Item($slideNumber)

        Remove-GeneratedNarrationShapes -Slide $slide

        $audioPath = [string]$entry.audio_path
        if ($audioPath) {
            $resolvedAudioPath = [System.IO.Path]::GetFullPath($audioPath)
            if (-not (Test-Path -LiteralPath $resolvedAudioPath)) {
                throw "Audio file not found for slide ${slideNumber}: $resolvedAudioPath"
            }
            try {
                Write-Output "slide=$slideNumber step=attach_audio path=$resolvedAudioPath"
                $shape = $slide.Shapes.AddMediaObject2($resolvedAudioPath, $false, $true, 6, 6, 20, 20)
                $shape.Name = "CodexNarration_$slideNumber"
                $shape.AnimationSettings.PlaySettings.PlayOnEntry = $true
                $shape.AnimationSettings.PlaySettings.HideWhileNotPlaying = $true
                $shape.AnimationSettings.PlaySettings.LoopUntilStopped = $false
            }
            catch {
                throw "Failed to attach audio on slide ${slideNumber} from path: $resolvedAudioPath. $($_.Exception.Message)"
            }
        }

        $transition = $slide.SlideShowTransition
        $transition.AdvanceOnTime = $true
        $transition.AdvanceTime = $duration
        $processedCount += 1

        if ($BatchSaveEvery -gt 0 -and $processedCount -lt $entryCount -and ($processedCount % $BatchSaveEvery) -eq 0) {
            Write-Output "step=checkpoint_save processed=$processedCount"
            $presentation.Save()
            $presentation = Reopen-Presentation -PowerPoint $powerPoint -Presentation $presentation -Path $resolvedWorkingPpt
        }
    }

    Write-Output "step=save"
    $presentation.Save()
    if (Test-Path -LiteralPath $resolvedOutputVideo) {
        Remove-Item -LiteralPath $resolvedOutputVideo -Force
    }
    Write-Output "step=create_video"
    $presentation.CreateVideo($resolvedOutputVideo, $true, 5, $Resolution, $FramesPerSecond, $Quality)
    Wait-ForVideoExport -Presentation $presentation -TargetPath $resolvedOutputVideo
}
finally {
    if ($presentation -ne $null) {
        $presentation.Close()
    }
    if ($powerPoint -ne $null) {
        $powerPoint.Quit()
    }
}
