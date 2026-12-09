# GitHub setup: private code, public exe

GitHub cannot make only the *releases* of a private repo public. The standard solution is **two repos**:

| Repo | Visibility | Contains |
| --- | --- | --- |
| `ginger-task-puller` | **Private** | All source code, history, build workflow |
| `ginger-task-puller-releases` | **Public** | Only a README + the downloadable `.exe` (in Releases) |

A GitHub Action in the private repo builds the exe and uploads it to the public repo's Releases.
Nobody outside your team can see the code.

## One-time setup (about 5 minutes)
1. Install **Git for Windows** (https://git-scm.com/download/win) and the **GitHub CLI** (https://cli.github.com/).
2. Unzip the project, open PowerShell in that folder and run:
   ```
   powershell -ExecutionPolicy Bypass -File .\setup_github.ps1
   ```
   It logs you in, creates both repos, pushes the code to the private one, and stores the access token.
3. When it asks for a token, create a **fine-grained personal access token** that can *only* write to the public repo
   (the script prints the exact clicks). This keeps the private code safe even if the token leaks.

Prefer clicking? Create the two repos on github.com (one Private, one Public), push this folder to the private one,
add a repository **variable** `RELEASES_REPO` = `YOU/ginger-task-puller-releases` and a **secret** `RELEASES_TOKEN`
(Settings -> Secrets and variables -> Actions).

## Releasing a new version
1. Edit `APP_VERSION` in `ginger_auto_bg.py` (e.g. `"1.0.1"`) and add a `## [1.0.1]` section to `CHANGELOG.md`.
2. ```
   git add -A
   git commit -m "Release 1.0.1"
   git tag v1.0.1
   git push origin main --tags
   ```
3. Open the **Actions** tab of the private repo. After ~3-5 minutes the public repo has a new release with
   `GingerTaskPuller.exe` and `SHA256.txt`. The tag must equal `APP_VERSION` or the build stops (on purpose).

Share this link with your team: `https://github.com/YOU/ginger-task-puller-releases/releases/latest`

## Daily version control
```
git pull                    # get the latest
git checkout -b my-change   # work on a branch
git add -A && git commit -m "What changed"
git push -u origin my-change   # then open a Pull Request on GitHub
```
Add teammates under **Settings -> Collaborators** of the private repo (they need a free GitHub account).

## Keep these private (already in `.gitignore`)
`ginger_ids.json`, `ginger_history.json`, `ginger_error.log`, `feedback/` - they contain Ginger IDs and task data.
Never put passwords or tokens in the code; the exe is public and can be unpacked.

## Good to know
- **SmartScreen:** unsigned exes show "Windows protected your PC" on first run (More info -> Run anyway). A code-signing
  certificate removes this (optional, paid).
- **Antivirus false alarms** happen with PyInstaller exes. The `SHA256.txt` lets users verify their download.
- **Free plan limits:** private repos get 2,000 Actions minutes per month (Windows minutes count double). One build
  is a few minutes, so this is plenty.
- **Token expiry:** the release token expires (1 year suggested). If a release fails with "Bad credentials", create a
  new token and run `gh secret set RELEASES_TOKEN --repo YOU/ginger-task-puller`.
- **Feedback e-mail:** set `FEEDBACK_EMAIL` at the top of `ginger_auto_bg.py` to a team mailbox before releasing.
  It is visible inside the public exe.
