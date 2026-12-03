# iLabsRequestManager
for managing iLabs request accross the core and maintaining records

## Getting started

### Prerequisites
- Windows with [Git](https://git-scm.com/downloads) and [uv](https://docs.astral.sh/uv/getting-started/installation/) installed.

### First-time setup
```powershell
git clone https://github.com/Kherrington/iLabsRequestManager.git
cd iLabsRequestManager
uv sync
```

Set your iLab API token (from iLab Administration > API Clients) for the current session:
```powershell
$env:ILAB_TOKEN = "your_token_here"
```
Alternatively, copy `.env.example` to `.env` and fill in the token.

### Run the app
```powershell
uv run ilabs
```

### Updating
Always pull the latest code first, then sync dependencies:
```powershell
git pull
uv sync
```
Running `uv sync` alone does not fetch new code; it only installs dependencies for the version you already have.
