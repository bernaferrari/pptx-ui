param([string]$Source, [string]$Destination, [switch]$Gallery)
$ErrorActionPreference = 'Stop'
try {
    $app = New-Object -ComObject PowerPoint.Application
} catch {
    Write-Output 'UNAVAILABLE'
    exit 0
}
try {
    $deck = $app.Presentations.Open($Source, -1, 0, 0)
    try {
        if (-not $Gallery) {
            $effects = $deck.Slides.Item(1).TimeLine.MainSequence
            if ($effects.Count -ne 1 -or $effects.Item(1).EffectType -ne 1 -or $effects.Item(1).Timing.TriggerType -ne 1 -or $effects.Item(1).Shape.Name -ne "viewer-title") { throw "Expected one click-triggered Appear effect on viewer-title." }
        }
        $deck.SaveAs($Destination, 32) # ppSaveAsPDF
        Write-Output ("OK|{0}|{1}" -f $deck.Slides.Count, $app.Version)
    } finally {
        $deck.Close()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck)
    }
} finally {
    if ($app.Presentations.Count -eq 0) { $app.Quit() }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
