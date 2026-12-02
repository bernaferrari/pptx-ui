param([string]$Source, [string]$Destination)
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
