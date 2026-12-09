<#
 One-time GitHub setup:
   1) PRIVATE repo  <you>/ginger-task-puller            (all the source code)
   2) PUBLIC  repo  <you>/ginger-task-puller-releases   (only a README + the exe in Releases)
   3) wires the build workflow so a tag like v1.0.0 publishes the exe to the public repo

 Run in PowerShell, inside this folder:   .\setup_github.ps1
 Needs: Git for Windows, GitHub CLI (gh).  Optional: -Owner <github user or org>
#>
param(
    [string]$Owner = "",
    [string]$SourceRepo = "ginger-task-puller",
    [string]$ReleasesRepo = "ginger-task-puller-releases"
)
$ErrorActionPreference = "Continue"   # native tools (git/gh) write progress to stderr; we check exit codes ourselves

function Need($cmd, $hint) {
    if (-not (Get-Command $cmd -ErrorAction SilentlyContinue)) { throw "$cmd was not found. $hint" }
}
Need git "Install Git for Windows: https://git-scm.com/download/win"
Need gh  "Install the GitHub CLI: https://cli.github.com/"

gh auth status *> $null
if ($LASTEXITCODE -ne 0) { gh auth login }
if (-not $Owner) { $Owner = (gh api user --jq .login).Trim() }
Write-Host "GitHub account/org: $Owner"

if (-not (git config user.name))  { git config --global user.name  (Read-Host "Your name for commits") }
if (-not (git config user.email)) { git config --global user.email (Read-Host "Your e-mail for commits") }

Set-Location $PSScriptRoot

# ---- 1) private source repo
if (-not (Test-Path ".git")) { git init -b main | Out-Null }
git add -A
git commit -m "Initial commit: GingerBitmapPro Task Puller" 2>$null | Out-Null
gh repo create "$Owner/$SourceRepo" --private --source . --remote origin --push
if ($LASTEXITCODE -ne 0) { throw "Could not create the private repo (does $Owner/$SourceRepo already exist?)" }
Write-Host "Private repo ready: https://github.com/$Owner/$SourceRepo"

# ---- 2) public releases repo (README only; the exe is attached to releases)
$tmp = Join-Path $env:TEMP "gtp-releases"
if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }
New-Item $tmp -ItemType Directory | Out-Null
(Get-Content "releases-repo\README.md" -Raw).Replace("OWNER", $Owner) | Set-Content -Encoding utf8 "$tmp\README.md"
foreach ($f in "TERMS_OF_USE.md", "DISCLAIMER.md", "PRIVACY.md", "LICENSE") { Copy-Item $f "$tmp\$f" }
Push-Location $tmp
git init -b main | Out-Null
git add -A
git commit -m "Public downloads" | Out-Null
gh repo create "$Owner/$ReleasesRepo" --public --source . --remote origin --push
$ok = $LASTEXITCODE
Pop-Location
if ($ok -ne 0) { throw "Could not create the public repo (does $Owner/$ReleasesRepo already exist?)" }
Write-Host "Public repo ready:  https://github.com/$Owner/$ReleasesRepo"

# ---- description + topics shown at the top of each repo ("About")
$descPrivate = "Private source: GingerBitmapPro Task Puller - automated task pulling, per-task time tracking and Excel reports (Windows, Python)."
$descPublic  = "Download GingerBitmapPro Task Puller (Windows .exe): automated task pulling, per-task time tracker and Excel reports. Unofficial tool."
gh repo edit "$Owner/$SourceRepo"   --description $descPrivate --add-topic windows --add-topic python --add-topic automation --add-topic tkinter --add-topic productivity
gh repo edit "$Owner/$ReleasesRepo" --description $descPublic  --add-topic windows --add-topic automation --add-topic productivity --add-topic time-tracker

# ---- 3) let the private repo publish into the public one
gh variable set RELEASES_REPO --body "$Owner/$ReleasesRepo" --repo "$Owner/$SourceRepo"
Write-Host ""
Write-Host "Last step - create an access token that may ONLY write releases to the public repo:"
Write-Host "  1. Open https://github.com/settings/personal-access-tokens/new"
Write-Host "  2. Name: task-puller-releases | Expiration: 1 year"
Write-Host "  3. Repository access: Only select repositories -> $ReleasesRepo"
Write-Host "  4. Permissions -> Repository -> Contents: Read and write"
Write-Host "  5. Generate token and paste it below"
$sec = Read-Host "Paste the token (input is hidden)" -AsSecureString
$plain = [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec))
$plain | gh secret set RELEASES_TOKEN --repo "$Owner/$SourceRepo"
if ($LASTEXITCODE -ne 0) { throw "Could not save the token secret" }
Write-Host ""
Write-Host "Done. To publish your first exe:"
Write-Host "  git tag v1.0.0"
Write-Host "  git push origin v1.0.0"
Write-Host "Watch the build in the Actions tab of the private repo."
