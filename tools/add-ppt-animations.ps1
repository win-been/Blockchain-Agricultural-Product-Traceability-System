param(
  [string]$PptxPath = "D:\Codex\product\outputs\高校实验室危化品领用与安全巡检存证系统答辩PPT.pptx"
)

$ErrorActionPreference = "Stop"

function Has-Text($shape) {
  try {
    return ($shape.HasTextFrame -and $shape.TextFrame.HasText)
  } catch {
    return $false
  }
}

function Get-ShapeText($shape) {
  if (-not (Has-Text $shape)) { return "" }
  try {
    return ($shape.TextFrame.TextRange.Text -replace "`r", " " -replace "`n", " ").Trim()
  } catch {
    return ""
  }
}

function Add-FadeEffect($sequence, $shape, [double]$duration = 0.32, [double]$delay = 0.02) {
  try {
    # MsoAnimEffectFade = 10, msoAnimateLevelNone = 0, msoAnimTriggerWithPrevious = 2.
    # Delay times create an ordered reveal without forcing the presenter to wait for every object.
    $effect = $sequence.AddEffect($shape, 10, 0, 2)
    $effect.Timing.Duration = $duration
    $effect.Timing.TriggerDelayTime = $delay
    return $true
  } catch {
    return $false
  }
}

function Clear-Animations($slide) {
  $sequence = $slide.TimeLine.MainSequence
  while ($sequence.Count -gt 0) {
    $sequence.Item(1).Delete()
  }
}

function Add-SlideAnimations($slide) {
  Clear-Animations $slide
  $sequence = $slide.TimeLine.MainSequence

  $shapes = @()
  foreach ($shape in $slide.Shapes) {
    $text = Get-ShapeText $shape
    $shapes += [pscustomobject]@{
      Shape = $shape
      Text = $text
      Type = [int]$shape.Type
      Left = [double]$shape.Left
      Top = [double]$shape.Top
      Width = [double]$shape.Width
      Height = [double]$shape.Height
    }
  }

  $brandTexts = @("LS", "LabSafety Chain")
  $pageLabels = @("01","02","03","04","05","06","07","08","09","10","11","12")

  $titleTexts = $shapes |
    Where-Object {
      $_.Text -and
      $_.Top -ge 55 -and $_.Top -le 130 -and
      $_.Left -lt 470 -and
      ($brandTexts -notcontains $_.Text) -and
      ($pageLabels -notcontains $_.Text)
    } |
    Sort-Object Top, Left

  $delay = 0.00
  foreach ($item in $titleTexts) {
    Add-FadeEffect $sequence $item.Shape 0.30 $delay | Out-Null
    $delay += 0.05
  }

  $pictures = $shapes |
    Where-Object { $_.Type -eq 13 -and $_.Width -gt 120 -and $_.Height -gt 90 } |
    Sort-Object Top, Left

  foreach ($item in $pictures) {
    Add-FadeEffect $sequence $item.Shape 0.45 0.16 | Out-Null
  }

  # Slides with horizontal process or metric flows benefit from ordered node animation.
  if ($slide.SlideIndex -in @(5, 11, 12)) {
    $flowItems = $shapes |
      Where-Object {
        $_.Top -gt 135 -and $_.Top -lt 310 -and
        $_.Width -gt 10 -and $_.Height -gt 6 -and
        $_.Left -gt 35 -and $_.Left -lt 670 -and
        ($_.Type -ne 13)
      } |
      Sort-Object Left, Top

    $delay = 0.20
    foreach ($item in $flowItems) {
      Add-FadeEffect $sequence $item.Shape 0.20 $delay | Out-Null
      $delay += 0.035
    }
  } else {
    $bodyTexts = $shapes |
      Where-Object {
        $_.Text.Length -gt 5 -and
        $_.Top -gt 125 -and
        $_.Top -lt 350 -and
        ($brandTexts -notcontains $_.Text) -and
        ($pageLabels -notcontains $_.Text)
      } |
      Sort-Object Top, Left

    $shown = 0
    $delay = 0.26
    foreach ($item in $bodyTexts) {
      if ($shown -ge 8) { break }
      Add-FadeEffect $sequence $item.Shape 0.25 $delay | Out-Null
      $delay += 0.07
      $shown += 1
    }
  }
}

$app = New-Object -ComObject PowerPoint.Application
$app.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
$presentation = $null
try {
  $presentation = $app.Presentations.Open($PptxPath, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse)
  foreach ($slide in $presentation.Slides) {
    Add-SlideAnimations $slide
  }
  $presentation.Save()
  Write-Output "Animations applied to $($presentation.Slides.Count) slides."
} finally {
  if ($presentation -ne $null) {
    $presentation.Close()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) | Out-Null
  }
  $app.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
}
