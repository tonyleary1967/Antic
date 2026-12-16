# Builds the folder to upload to the web host: addin\src and addin\assets, plus the manifest for that site.
# Leaves out addin\dev (sample data exported from the workbook - it must not go online) and the README.
#
#   & tools\build-publish.ps1 -Channel test     try a build first (only your own Excel installs the test add-in)
#   & tools\build-publish.ps1 -Channel live     what the businesses use
#
# The addresses, add-in IDs and names are in tools\hosting.json (see docs\hosting.md).
# Output: publish\<channel>\site\ (upload everything inside it to that channel's GitHub repository) and
# publish\<channel>\manifest.xml (the same file is also in the site, so admins can deploy it from its address).
# -BaseUrl overrides the channel's address (for example to try another host).
param(
    [ValidateSet('live', 'test')] [string]$Channel = 'test',
    [string]$BaseUrl
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$cfg = (Get-Content (Join-Path $PSScriptRoot 'hosting.json') -Raw -Encoding UTF8 | ConvertFrom-Json).$Channel
if (-not $BaseUrl) { $BaseUrl = $cfg.baseUrl }
if (-not $BaseUrl) { throw "No address for the $Channel site yet: set $Channel.baseUrl (and domain) in tools\hosting.json - see docs\hosting.md" }
$BaseUrl = $BaseUrl.TrimEnd('/')
if ($BaseUrl -notmatch '^https://') { throw 'The address must start with https://' }

$src = Join-Path $root 'addin'
$pub = Join-Path $root "publish\$Channel"
$out = Join-Path $pub 'site'
if (Test-Path $pub) { Remove-Item $pub -Recurse -Force }
New-Item -ItemType Directory $out | Out-Null
Copy-Item (Join-Path $src 'src') $out -Recurse
Copy-Item (Join-Path $src 'assets') $out -Recurse
$utf8 = New-Object Text.UTF8Encoding $false

# The hosted panel has no sample data: drop the script tag that loads it
$page = Join-Path $out 'src\taskpane.html'
$html = [IO.File]::ReadAllText($page)
$html = [regex]::Replace($html, '\s*<script src="\.\./dev/(mock|demo)-data\.js"[^>]*></script>', '')
# Version stamp: GitHub Pages lets browsers keep files for 10 minutes, so every script and stylesheet gets ?v=<build time>
# (a new upload is then fetched fresh), and the home screen shows the version that is running.
# data-channel="test" shows a TEST badge in the panel's title bar.
$version = Get-Date -Format 'yyyy-MM-dd HH:mm'
$tag = Get-Date -Format 'yyyyMMddHHmm'
$html = [regex]::Replace($html, '(src|href)="(js/[^"?]+\.js|styles\.css)"', "`$1=`"`$2?v=$tag`"")
$html = $html.Replace('<body>', "<body data-version=`"$version`" data-channel=`"$Channel`">")
# Self-update: the page itself can also be up to 10 minutes old, so on opening it fetches version.json (never cached)
# and, if a newer upload exists, reloads as taskpane.html?v=<new> - a new address, so the cache can't serve the old page
$check = @"
  <script>
    (function () {
      var mine = '$tag';
      try {
        fetch('version.json?t=' + Date.now(), { cache: 'no-store' }).then(function (r) { return r.json(); }).then(function (v) {
          if (v && v.tag && v.tag !== mine && location.search.indexOf('v=' + v.tag) < 0) location.replace(location.pathname + '?v=' + v.tag);
        }).catch(function () {});
      } catch (e) {}
    })();
  </script>
"@
$html = $html.Replace('</title>', "</title>`n$check")
[IO.File]::WriteAllText((Join-Path $out 'src\version.json'), "{ `"tag`": `"$tag`", `"version`": `"$version`", `"channel`": `"$Channel`" }", $utf8)
[IO.File]::WriteAllText($page, $html, $utf8)
# The print page (output.html, opened from the panel with a fresh address each time) gets the same ?v= on its files
$outPage = Join-Path $out 'src\output.html'
$outHtml = [IO.File]::ReadAllText($outPage)
$outHtml = [regex]::Replace($outHtml, '(src|href)="(js/[^"?]+\.js|output\.css)"', "`$1=`"`$2?v=$tag`"")
[IO.File]::WriteAllText($outPage, $outHtml, $utf8)

# The manual gives administrators the manifest's address: fill in this site's
$manual = Join-Path $out 'src\manual\index.html'
[IO.File]::WriteAllText($manual, [IO.File]::ReadAllText($manual).Replace('https://&lt;Antic address&gt;', $BaseUrl), $utf8)

# Manifest: every https://localhost:3000 becomes the site's address; the test add-in gets its own ID and name,
# so it can be installed beside the live one
$manifest = [IO.File]::ReadAllText((Join-Path $src 'manifest.xml'))
$origin = ([Uri]$BaseUrl).GetLeftPart([UriPartial]::Authority)    # AppDomain takes the origin only, not a path
$manifest = $manifest.Replace('<AppDomain>https://localhost:3000</AppDomain>', "<AppDomain>$origin</AppDomain>")
$manifest = $manifest.Replace('https://localhost:3000', $BaseUrl)
$manifest = [regex]::Replace($manifest, '<Id>[^<]+</Id>', "<Id>$($cfg.id)</Id>")
if ($cfg.name -ne 'Antic') {
    $manifest = $manifest.Replace('<DisplayName DefaultValue="Antic"/>', "<DisplayName DefaultValue=`"$($cfg.name)`"/>")
    $manifest = $manifest.Replace('<bt:String id="Group.Label" DefaultValue="Antic"/>', "<bt:String id=`"Group.Label`" DefaultValue=`"$($cfg.name)`"/>")
    $manifest = $manifest.Replace('<bt:String id="Open.Label" DefaultValue="Antic"/>', "<bt:String id=`"Open.Label`" DefaultValue=`"$($cfg.name)`"/>")
    $manifest = $manifest.Replace('DefaultValue="Antic is ready"', "DefaultValue=`"$($cfg.name) is ready`"")
    # Its own ribbon control IDs too: with both add-ins installed, the same Group/Control/Taskpane IDs clash, and
    # Excel showed the live button for a moment at start-up and then dropped it (16/12/2026).
    foreach ($ctl in 'Group', 'Open', 'Taskpane') { $manifest = $manifest.Replace("`"Tacheter.$ctl`"", "`"AnticTest.$ctl`"").Replace(">Tacheter.$ctl<", ">AnticTest.$ctl<") }
}
[xml]$parsed = $manifest   # fails loudly if the XML is broken
if ($parsed.OfficeApp.Id -ne $cfg.id) { throw 'The manifest ID was not set' }
[IO.File]::WriteAllText((Join-Path $pub 'manifest.xml'), $manifest, $utf8)
[IO.File]::WriteAllText((Join-Path $out 'manifest.xml'), $manifest, $utf8)   # hosted: admins can deploy from <address>/manifest.xml
# Lasting copies, written only when the content changes: addin\manifest-<channel>.xml for the record, and the
# shared-folder catalog %USERPROFILE%\TacheterCatalog (\\<PC>\TacheterCatalog) that Excel on this PC installs from
# (Home > Add-ins > More Add-ins > Shared Folder): manifest.xml (live) and manifest-test.xml (test).
foreach ($copy in (Join-Path $src "manifest-$Channel.xml"), (Join-Path $env:USERPROFILE "TacheterCatalog\$($cfg.catalogFile)")) {
    New-Item -ItemType Directory -Force (Split-Path $copy) | Out-Null
    $old = if (Test-Path $copy) { [IO.File]::ReadAllText($copy) } else { '' }
    if ($old -ne $manifest) { [IO.File]::WriteAllText($copy, $manifest, $utf8); "  updated $copy (reinstall in Excel may be needed)" }
}

# GitHub Pages: a custom domain is kept in a CNAME file at the top of the site (uploading without it would drop the domain)
if ($cfg.domain) { [IO.File]::WriteAllText((Join-Path $out 'CNAME'), $cfg.domain, $utf8) }

if (Select-String -Path $page -Pattern '/dev/' -SimpleMatch -List) { throw 'taskpane.html still loads the sample or demo data' }
"Built the $Channel site for $BaseUrl in $out"
Get-ChildItem $out -Recurse -File -Force | ForEach-Object { '  ' + $_.FullName.Substring($out.Length + 1) }
