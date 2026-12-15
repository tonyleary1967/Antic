# Minimal static web server for previewing the add-in in a browser (http://localhost:8321/src/taskpane.html).
# Serves one folder only (addin by default; -Root website for the web site), to this computer only. Stop with Ctrl+C.
param([int]$Port = $(if ($env:PORT) { [int]$env:PORT } else { 8321 }), [string]$Root = 'addin', [string]$Start = '/src/taskpane.html')
$root = Join-Path (Split-Path $PSScriptRoot -Parent) $Root
$types = @{ '.html'='text/html; charset=utf-8'; '.js'='text/javascript; charset=utf-8'; '.css'='text/css; charset=utf-8';
            '.png'='image/png'; '.svg'='image/svg+xml'; '.json'='application/json'; '.xml'='application/xml'; '.ico'='image/x-icon'; '.webp'='image/webp'; '.jpg'='image/jpeg'; '.woff2'='font/woff2' }
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
$listener.Start()
Write-Host "Serving $root on http://localhost:$Port/"
try {
    while ($listener.IsListening) {
        $ctx = $listener.GetContext()
        try {
            $path = [Uri]::UnescapeDataString($ctx.Request.Url.AbsolutePath.TrimStart('/'))
            if (-not $path) { $ctx.Response.Redirect($Start); $ctx.Response.Close(); continue }
            $file = [IO.Path]::GetFullPath((Join-Path $root $path))
            if (-not $file.StartsWith($root, [StringComparison]::OrdinalIgnoreCase) -or -not (Test-Path $file -PathType Leaf)) {
                $ctx.Response.StatusCode = 404; $ctx.Response.Close(); continue
            }
            $bytes = [IO.File]::ReadAllBytes($file)
            $ext = [IO.Path]::GetExtension($file).ToLower()
            $ctx.Response.ContentType = if ($types[$ext]) { $types[$ext] } else { 'application/octet-stream' }
            $ctx.Response.Headers.Add('Cache-Control', 'no-store')
            $ctx.Response.ContentLength64 = $bytes.Length
            if ($ctx.Request.HttpMethod -ne 'HEAD') { $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length) }
            $ctx.Response.Close()
        } catch {
            Write-Host "request failed: $($_.Exception.Message)"
            try { $ctx.Response.Abort() } catch {}
        }
    }
} finally { $listener.Stop() }
