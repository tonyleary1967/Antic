# Minimal static web server for previewing the add-in in a browser (http://localhost:8321/src/taskpane.html).
# Serves one folder only (addin by default; -Root website for the web site), to this computer only. Stop with Ctrl+C.
param([int]$Port = $(if ($env:PORT) { [int]$env:PORT } else { 8321 }), [string]$Root = 'addin', [string]$Start = '/src/taskpane.html')
$root = Join-Path (Split-Path $PSScriptRoot -Parent) $Root
$types = @{ '.html'='text/html; charset=utf-8'; '.js'='text/javascript; charset=utf-8'; '.css'='text/css; charset=utf-8';
            '.png'='image/png'; '.svg'='image/svg+xml'; '.json'='application/json'; '.xml'='application/xml'; '.ico'='image/x-icon'; '.webp'='image/webp'; '.webm'='video/webm'; '.mp4'='video/mp4'; '.jpg'='image/jpeg'; '.woff2'='font/woff2' }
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
            $ext = [IO.Path]::GetExtension($file).ToLower()
            $ctx.Response.ContentType = if ($types[$ext]) { $types[$ext] } else { 'application/octet-stream' }
            $ctx.Response.Headers.Add('Cache-Control', 'no-store')
            $ctx.Response.Headers.Add('Accept-Ranges', 'bytes')
            # Range requests (videos ask for the file a piece at a time): send at most 4 MB per answer, so a
            # large file never ties the server up. Without a Range header the whole file is sent, in chunks.
            $size = (Get-Item $file).Length
            $from = 0; $to = $size - 1
            $range = $ctx.Request.Headers['Range']
            if ($range -match '^bytes=(\d*)-(\d*)$' -and $size -gt 0) {
                if ($matches[1] -ne '') { $from = [int64]$matches[1]; if ($matches[2] -ne '') { $to = [Math]::Min([int64]$matches[2], $size - 1) } }
                elseif ($matches[2] -ne '') { $from = [Math]::Max(0, $size - [int64]$matches[2]) }
                if ($from -gt $to) { $ctx.Response.StatusCode = 416; $ctx.Response.Headers.Add('Content-Range', "bytes */$size"); $ctx.Response.Close(); continue }
                $to = [Math]::Min($to, $from + 4MB - 1)
                $ctx.Response.StatusCode = 206
                $ctx.Response.Headers.Add('Content-Range', "bytes $from-$to/$size")
            }
            $count = $to - $from + 1
            $ctx.Response.ContentLength64 = [Math]::Max(0, $count)
            if ($ctx.Request.HttpMethod -ne 'HEAD' -and $count -gt 0) {
                $fs = [IO.File]::OpenRead($file)
                try {
                    [void]$fs.Seek($from, 'Begin')
                    $buf = New-Object byte[] 65536
                    $left = $count
                    while ($left -gt 0) {
                        $n = $fs.Read($buf, 0, [int][Math]::Min($buf.Length, $left))
                        if ($n -le 0) { break }
                        $ctx.Response.OutputStream.Write($buf, 0, $n)
                        $left -= $n
                    }
                } finally { $fs.Dispose() }
            }
            $ctx.Response.Close()
        } catch {
            Write-Host "request failed: $($_.Exception.Message)"
            try { $ctx.Response.Abort() } catch {}
        }
    }
} finally { $listener.Stop() }
