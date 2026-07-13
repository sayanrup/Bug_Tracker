param([int]$Port = 5500)

$root = $PSScriptRoot
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
$listener.Start()
Write-Host "Serving $root at http://localhost:$Port/"

$mime = @{
  ".html" = "text/html"; ".css" = "text/css"; ".js" = "application/javascript";
  ".csv" = "text/csv"; ".json" = "application/json"; ".svg" = "image/svg+xml";
  ".png" = "image/png"; ".ico" = "image/x-icon";
}

while ($listener.IsListening) {
  $context = $null
  try {
    $context = $listener.GetContext()
    $req = $context.Request
    $res = $context.Response
    $res.SendChunked = $true

    $path = $req.Url.AbsolutePath
    if ($path -eq "/") { $path = "/index.html" }
    $filePath = Join-Path $root ($path.TrimStart("/"))

    if (Test-Path $filePath -PathType Leaf) {
      $ext = [System.IO.Path]::GetExtension($filePath)
      $contentType = $mime[$ext]
      if (-not $contentType) { $contentType = "application/octet-stream" }
      $res.ContentType = $contentType
      if ($req.HttpMethod -ne "HEAD") {
        $bytes = [System.IO.File]::ReadAllBytes($filePath)
        $res.OutputStream.Write($bytes, 0, $bytes.Length)
      }
    } else {
      $res.StatusCode = 404
      if ($req.HttpMethod -ne "HEAD") {
        $msg = [System.Text.Encoding]::UTF8.GetBytes("404 Not Found: $path")
        $res.OutputStream.Write($msg, 0, $msg.Length)
      }
    }
  } catch {
    Write-Host "Request error: $_"
  } finally {
    if ($context) {
      try { $context.Response.OutputStream.Close() } catch {}
    }
  }
}
