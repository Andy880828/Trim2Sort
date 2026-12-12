#!/usr/bin/env bash
# ---------------------------------------------------------------------------
# Trim2Sort launcher for Linux and macOS (counterpart of execute(...).bat):
# update -> install packages -> download tools -> start.
#
# Keep LF line endings and the executable bit; .gitattributes and
# app/tests/test_launcher.py enforce both. On macOS this file is started by
# "execute(...).command" (double-click in Finder); on Linux run it from a terminal:
#     ./execute.sh
# The old-layout migration (migrate_layout.ps1) is Windows-only and not needed here.
# ---------------------------------------------------------------------------
cd "$(dirname "$0")" || exit 1
ROOT="$(pwd)"

# Clear virtualenv variables left over from other projects.
unset VIRTUAL_ENV VENV_DIR

case "$(uname -s)" in
    Darwin)
        GIT_HELP="Run: xcode-select --install   (or: brew install git)"
        ;;
    *)
        GIT_HELP="Debian/Ubuntu: sudo apt install git | Fedora: sudo dnf install git | Arch: sudo pacman -S git"
        ;;
esac

echo "Checking network connection..."
if command -v curl >/dev/null 2>&1; then
    if curl -fsS -m 8 -o /dev/null https://github.com; then
        echo "Network connection OK."
    else
        echo "Warning: Network connection check failed. Git pull may not work."
        echo "Continuing anyway..."
    fi
else
    echo "Warning: curl is not installed, so the network check and the uv installer are unavailable."
fi

# Git is required for updates. Without it, stop and say how to install it
# instead of silently starting a version that can never update.
echo "Checking if Git is installed..."
if ! command -v git >/dev/null 2>&1; then
    echo
    echo "Git is not installed. Trim2Sort needs it to update itself."
    echo "$GIT_HELP"
    echo "Then run this launcher again."
    echo "(Git 未安裝，請先安裝後再執行一次。)"
    exit 1
fi

# If the update fails the program still starts, but it is an OLD version.
# Say so here; the program also shows a Chinese dialog with the reason.
echo "Updating repository with git pull..."
if ! git pull; then
    echo
    echo "============================================================"
    echo " WARNING: UPDATE FAILED - an OLD version will be started."
    echo " The reason is in the git message above. Common causes:"
    echo "   - no network connection"
    echo "   - files in this folder were edited locally"
    echo " Trim2Sort will show the details after it starts."
    echo "============================================================"
    echo
fi

cd "$ROOT/app" || exit 1

echo "Checking if uv is installed..."
if ! command -v uv >/dev/null 2>&1; then
    # The installer puts uv in ~/.local/bin (older versions: ~/.cargo/bin).
    export PATH="$HOME/.local/bin:$HOME/.cargo/bin:$PATH"
fi
if ! command -v uv >/dev/null 2>&1; then
    echo "uv not found. Installing uv..."
    if command -v curl >/dev/null 2>&1; then
        curl -LsSf https://astral.sh/uv/install.sh | sh
        export PATH="$HOME/.local/bin:$HOME/.cargo/bin:$PATH"
    fi
    if ! command -v uv >/dev/null 2>&1; then
        echo "Could not install uv automatically. Install it from https://docs.astral.sh/uv/ and run this launcher again."
        exit 1
    fi
fi

echo "Installing Python packages..."
uv sync

# Download missing external tools (vsearch, BLAST+) and verify their sha256.
# When everything is already present this only checks them.
echo "Checking external tools..."
if ! uv run python -m src.utils.tools; then
    echo "Warning: some external tools are not ready. Trim2Sort will show the details after it starts."
fi

echo "Starting Trim2Sort..."
uv run python -m src.main
