# Test OneNote COM from PowerShell
$onenote = New-Object -ComObject OneNote.Application

Write-Host "Connected to OneNote"
Write-Host "Type: $($onenote.GetType().FullName)"

# Try to call GetHierarchy
try {
    [ref]$xml = ""
    $onenote.GetHierarchy("", [Microsoft.Office.Interop.OneNote.HierarchyScope]::hsSections, $xml)
    Write-Host "GetHierarchy succeeded!"
    Write-Host "XML Length: $($xml.Value.Length)"
    Write-Host "First 200 chars: $($xml.Value.Substring(0, [Math]::Min(200, $xml.Value.Length)))"
} catch {
    Write-Host "GetHierarchy failed: $_"
    Write-Host "Error details: $($_.Exception.Message)"
    
    # Try without enum
    try {
        [ref]$xml = ""
        $onenote.GetHierarchy("", 2, $xml)
        Write-Host "`nRetry with numeric scope succeeded!"
        Write-Host "XML Length: $($xml.Value.Length)"
    } catch {
        Write-Host "`nRetry also failed: $_"
    }
}
