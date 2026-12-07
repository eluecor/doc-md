param(
  [int]$Port = 8090,
  [switch]$NoBrowser,
  [int]$MaxRequests = 0
)

$ErrorActionPreference = 'Stop'
$Root = [System.IO.Path]::GetFullPath($PSScriptRoot)
$RootWithSep = $Root.TrimEnd('\') + '\'

# Stop any previous DocxMD Studio server.ps1 process
try {
  Get-CimInstance Win32_Process -Filter "Name = 'powershell.exe'" -ErrorAction SilentlyContinue | Where-Object {
    $_.ProcessId -ne $PID -and $_.CommandLine -like "*server.ps1*" -and $_.CommandLine -like "*docx-markdown-studio*"
  } | ForEach-Object {
    Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue
  }
  Start-Sleep -Milliseconds 250
} catch {}

$MimeTypes = @{
  '.html' = 'text/html; charset=utf-8'
  '.htm'  = 'text/html; charset=utf-8'
  '.css'  = 'text/css; charset=utf-8'
  '.js'   = 'application/javascript; charset=utf-8'
  '.mjs'  = 'application/javascript; charset=utf-8'
  '.json' = 'application/json; charset=utf-8'
  '.svg'  = 'image/svg+xml'
  '.png'  = 'image/png'
  '.jpg'  = 'image/jpeg'
  '.jpeg' = 'image/jpeg'
  '.webp' = 'image/webp'
  '.docx' = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  '.md'   = 'text/markdown; charset=utf-8'
}

$listener = $null
$selectedPort = $Port

for ($attempt = 0; $attempt -lt 10; $attempt++) {
  $candidate = $Port + $attempt
  $testListener = $null
  try {
    $testListener = New-Object System.Net.HttpListener
    $testListener.Prefixes.Add("http://127.0.0.1:$candidate/")
    $testListener.Start()
    $listener = $testListener
    $selectedPort = $candidate
    break
  } catch {
    if ($testListener) { $testListener.Close() }
  }
}

if (-not $listener) {
  Write-Error "No se pudo iniciar el servidor en los puertos $Port..$($Port + 9)."
  exit 1
}

$url = "http://127.0.0.1:$selectedPort/"
Write-Host "====================================================" -ForegroundColor Cyan
Write-Host "  DocxMD Studio - Servidor Local PowerShell" -ForegroundColor Cyan
Write-Host "  URL: $url" -ForegroundColor Green
Write-Host "  Carpeta: $Root" -ForegroundColor DarkGray
Write-Host "  Pulsa Ctrl+C o cierra esta ventana para detenerlo." -ForegroundColor Yellow
Write-Host "====================================================" -ForegroundColor Cyan

if (-not $NoBrowser) {
  try { Start-Process $url | Out-Null } catch {}
}

$handled = 0
try {
  while ($listener.IsListening) {
    $context = $listener.GetContext()
    $request = $context.Request
    $response = $context.Response

    try {
      $rawPath = $request.Url.AbsolutePath
      $relPath = [System.Uri]::UnescapeDataString($rawPath).TrimStart('/')
      if ([string]::IsNullOrWhiteSpace($relPath)) { $relPath = 'index.html' }

      $candidatePath = [System.IO.Path]::GetFullPath((Join-Path $Root $relPath))
      $isInsideRoot = $candidatePath.Equals($Root, [System.StringComparison]::OrdinalIgnoreCase) -or
        $candidatePath.StartsWith($RootWithSep, [System.StringComparison]::OrdinalIgnoreCase)

      if (-not $isInsideRoot) {
        $response.StatusCode = 403
        $bytes = [System.Text.Encoding]::UTF8.GetBytes('403 Forbidden')
        $response.OutputStream.Write($bytes, 0, $bytes.Length)
      } elseif (Test-Path -LiteralPath $candidatePath -PathType Leaf) {
        $ext = [System.IO.Path]::GetExtension($candidatePath).ToLowerInvariant()
        $mime = if ($MimeTypes.ContainsKey($ext)) { $MimeTypes[$ext] } else { 'application/octet-stream' }
        $bytes = [System.IO.File]::ReadAllBytes($candidatePath)
        $response.StatusCode = 200
        $response.ContentType = $mime
        $response.Headers['Cache-Control'] = 'no-cache'
        $response.ContentLength64 = $bytes.Length
        $response.OutputStream.Write($bytes, 0, $bytes.Length)
      } else {
        $response.StatusCode = 404
        $bytes = [System.Text.Encoding]::UTF8.GetBytes('404 Not Found')
        $response.ContentType = 'text/plain; charset=utf-8'
        $response.OutputStream.Write($bytes, 0, $bytes.Length)
      }
    } finally {
      $response.OutputStream.Close()
    }

    $handled++
    if ($MaxRequests -gt 0 -and $handled -ge $MaxRequests) { break }
  }
} finally {
  $listener.Stop()
  $listener.Close()
}
