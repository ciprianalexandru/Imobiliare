$ErrorActionPreference = 'Stop'
$apiUrl = 'http://127.0.0.1:5000/health'
$viewerUrl = 'http://127.0.0.1:8080/property_viewer.html'

try {
    $health = Invoke-WebRequest -Uri $apiUrl -UseBasicParsing -TimeoutSec 3
} catch {
    throw "The saver server is not running. Start it first with .\run.ps1 from the viewer folder. $($_.Exception.Message)"
}
if (($health.Content | ConvertFrom-Json).status -ne 'ok') {
    throw "The saver server at $apiUrl did not return a healthy status."
}

try {
    $page = Invoke-WebRequest -Uri $viewerUrl -UseBasicParsing -TimeoutSec 3
} catch {
    $fallbackUrl = 'http://127.0.0.1:8080/viewer/property_viewer.html'
    try {
        $page = Invoke-WebRequest -Uri $fallbackUrl -UseBasicParsing -TimeoutSec 3
        $viewerUrl = $fallbackUrl
    } catch {
        throw "The viewer page is not being served. Start the viewer server with .\run.ps1 from the viewer folder. $($_.Exception.Message)"
    }
}
if ($page.Content -notmatch 'id="propertyFrame"') {
    throw "The page at $viewerUrl is not the property viewer."
}

Start-Process $viewerUrl
