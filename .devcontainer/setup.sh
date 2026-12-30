#!/usr/bin/env bash
# .devcontainer/setup.sh — runs once inside the container after creation.
# Safe to re-run; all steps are idempotent.
set -euo pipefail

# ── System packages ───────────────────────────────────────────────────────────
echo "→ Installing system packages (vim, jq, ripgrep)…"
sudo apt-get update -qq && sudo apt-get install -y --no-install-recommends vim jq ripgrep

# ── Security scanner ──────────────────────────────────────────────────────────
echo "→ Installing Trivy…"
if ! command -v trivy >/dev/null 2>&1; then
    curl -fsSL https://raw.githubusercontent.com/aquasecurity/trivy/main/contrib/install.sh \
        | sudo sh -s -- -b /usr/local/bin v0.77.0
fi

# ── Python dev tools ──────────────────────────────────────────────────────────
# Install the same tools used by CI so local and CI environments match.
echo "→ Installing project with dev dependencies…"
cd /workspace
python -m pip install --upgrade pip
python -m pip install -e '.[dev]'

# ── Host credentials ──────────────────────────────────────────────────────────
# Host config (~/.gitconfig, ~/.ssh, ~/.config/gh) is bind-mounted directly into
# the container user's home, so the host's `git` and `gh` logins are reused
# as-is — no copy step and no re-authentication. A bind mount keeps the host
# uid, which usually differs from the container user, so grant the container
# user ownership of the mounted paths (otherwise a 0600 hosts.yml/key is
# unreadable and gh/ssh fail).
echo "→ Fixing ownership of mounted host config…"
for path in "$HOME/.gitconfig" "$HOME/.ssh" "$HOME/.config/gh"; do
    if [ -e "$path" ]; then
        sudo chown -R "$(id -u):$(id -g)" "$path"
    fi
done

echo ""
echo "✅ Container setup complete."
echo "   Workspace : /workspace"
echo "   Python    : $(python --version)"
echo "   pip       : $(pip --version | cut -d' ' -f2)"
echo "   ruff      : $(ruff --version 2>&1 | head -1)"
echo "   pytest    : $(pytest --version 2>&1 | head -1)"
echo "   gh        : $(gh --version 2>&1 | head -1)"
echo "   gh auth   : $(gh auth status 2>&1 | head -1 || true)"
