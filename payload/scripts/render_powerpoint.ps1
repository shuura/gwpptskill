param([Parameter(Mandatory=$true)][string]$Pptx,[Parameter(Mandatory=$true)][string]$Output)
$ErrorActionPreference='Stop'
$sourcePath=(Resolve-Path -LiteralPath $Pptx).Path
& python (Join-Path $PSScriptRoot "course_review.py") check $sourcePath
if($LASTEXITCODE -ne 0){throw "Default slide placeholders must be removed before delivery."}
$outputPath=[IO.Path]::GetFullPath($Output)
New-Item -ItemType Directory -Path $outputPath -Force | Out-Null
$powerpoint=New-Object -ComObject PowerPoint.Application
$deck=$null
$previousAlerts=$null
try {
    try {
        $previousAlerts=$powerpoint.DisplayAlerts
        $powerpoint.DisplayAlerts=1  # ppAlertsNone
    } catch { Write-Verbose $_ }
    # Read-only, no visible document window. Do not touch other open decks.
    $deck=$powerpoint.Presentations.Open($sourcePath,-1,0,0)
    for($index=1;$index -le $deck.Slides.Count;$index++){
        $name='page-{0:D3}.png' -f $index
        $deck.Slides.Item($index).Export((Join-Path $outputPath $name),'PNG',1280,720)
    }
    Write-Output ('Rendered {0} slides' -f $deck.Slides.Count)
} finally {
    try {
        if($null -ne $deck){$deck.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)}
    } finally {
        if($null -ne $previousAlerts){
            try { $powerpoint.DisplayAlerts=$previousAlerts } catch { Write-Verbose $_ }
        }
        # Leave unrelated presentations running.
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($powerpoint)
    }
}
