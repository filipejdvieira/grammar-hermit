#!/usr/bin/env bash
# Grammar Hermit installer for Ubuntu/Debian with an NVIDIA GPU.
#
# Installs: Ollama + a local model, LanguageTool (as a local service), the Python tool and the `hermit` command.
# Then cuts Ollama and LanguageTool off from the network, so documents can't leave the machine.
#
# Usage:  sudo ./setup.sh [--model TAG] [--no-network-block] [--skip-model]
#
# Run it while the machine still has internet access: it downloads everything first, then locks down.

set -euo pipefail

MODEL="ministral-3:14b"
NETWORK_BLOCK=1
PULL_MODEL=1
PREFIX=/opt/grammar-hermit
LT_DIR=/opt/languagetool
LT_URL="https://languagetool.org/download/LanguageTool-stable.zip"
HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

while [[ $# -gt 0 ]]; do
  case "$1" in
    --model) MODEL="$2"; shift 2 ;;
    --no-network-block) NETWORK_BLOCK=0; shift ;;
    --skip-model) PULL_MODEL=0; shift ;;
    -h|--help) sed -n '2,9p' "$0"; exit 0 ;;
    *) echo "Unknown option: $1" >&2; exit 1 ;;
  esac
done

step() { printf '\n\033[1m==> %s\033[0m\n' "$*"; }
warn() { printf '\033[33mWarning:\033[0m %s\n' "$*"; }

if [[ $EUID -ne 0 ]]; then
  echo "Please run with sudo: sudo ./setup.sh" >&2
  exit 1
fi
if ! command -v apt-get >/dev/null; then
  echo "This installer supports Ubuntu/Debian (apt). See README.md for manual steps." >&2
  exit 1
fi

step "Checking the GPU"
if command -v nvidia-smi >/dev/null && nvidia-smi >/dev/null 2>&1; then
  nvidia-smi --query-gpu=name,memory.total --format=csv,noheader
else
  warn "nvidia-smi doesn't work. Install the NVIDIA driver first (Ubuntu: sudo ubuntu-drivers install; reboot)."
  warn "Continuing, but the model will run on the CPU and be very slow."
fi

FREE_GB=$(df -BG --output=avail / | tail -1 | tr -dc '0-9')
if [[ ${FREE_GB:-0} -lt 20 ]]; then
  warn "Only ${FREE_GB} GB free on /. About 15 GB are needed (model + LanguageTool)."
fi

step "Installing system packages (Python venv, Java, unzip, curl)"
apt-get update -q
apt-get install -y -q python3-venv openjdk-17-jre-headless unzip curl wget

step "Installing Ollama"
if command -v ollama >/dev/null; then
  echo "Ollama is already installed: $(ollama --version 2>/dev/null | head -1)"
else
  curl -fsSL https://ollama.com/install.sh | sh
fi
mkdir -p /etc/systemd/system/ollama.service.d
install -m 644 "$HERE/systemd/ollama-shared.conf" /etc/systemd/system/ollama.service.d/shared.conf
# while downloading the model, the network block must not be active yet
rm -f /etc/systemd/system/ollama.service.d/no-network.conf
systemctl daemon-reload
systemctl enable --now ollama
systemctl restart ollama
sleep 3

if [[ $PULL_MODEL -eq 1 ]]; then
  step "Downloading the model $MODEL (about 9 GB)"
  ollama pull "$MODEL"
fi

step "Installing LanguageTool"
if [[ -f "$LT_DIR/languagetool-server.jar" ]]; then
  echo "LanguageTool is already installed in $LT_DIR"
else
  TMP=$(mktemp -d)
  wget -q --show-progress -O "$TMP/lt.zip" "$LT_URL"
  unzip -q "$TMP/lt.zip" -d "$TMP"
  mv "$TMP"/LanguageTool-* "$LT_DIR"
  rm -rf "$TMP"
fi
id languagetool >/dev/null 2>&1 || useradd --system --no-create-home languagetool
chown -R languagetool:languagetool "$LT_DIR"
install -m 644 "$HERE/systemd/languagetool.service" /etc/systemd/system/languagetool.service
mkdir -p /etc/systemd/system/languagetool.service.d

step "Installing Grammar Hermit in $PREFIX"
mkdir -p "$PREFIX"
[[ -d "$PREFIX/.venv" ]] || python3 -m venv "$PREFIX/.venv"
"$PREFIX/.venv/bin/pip" install -q --upgrade pip
"$PREFIX/.venv/bin/pip" install -q -r "$HERE/requirements.txt"
for module in grammar_hermit.py hermit_docx.py hermit_names.py hermit_queue.py; do
  install -m 644 "$HERE/$module" "$PREFIX/$module"
done
# shared queue: one run on the GPU at a time (every user must be able to take the lock and update the status)
for f in queue.lock queue.status; do
  [[ -f "$PREFIX/$f" ]] || touch "$PREFIX/$f"
  chmod 666 "$PREFIX/$f"
done
if [[ ! -f "$PREFIX/wordlist.txt" ]]; then
  install -m 644 "$HERE/wordlist.example.txt" "$PREFIX/wordlist.txt"
fi
cat > /usr/local/bin/hermit <<EOF
#!/bin/sh
# default model chosen at install time; override with --models or HERMIT_MODEL
export HERMIT_MODEL="\${HERMIT_MODEL:-$MODEL}"
exec $PREFIX/.venv/bin/python $PREFIX/grammar_hermit.py "\$@"
EOF
chmod 755 /usr/local/bin/hermit

if [[ $NETWORK_BLOCK -eq 1 ]]; then
  step "Cutting Ollama and LanguageTool off from the network (they keep working locally)"
  install -m 644 "$HERE/systemd/no-network.conf" /etc/systemd/system/ollama.service.d/no-network.conf
  install -m 644 "$HERE/systemd/no-network.conf" /etc/systemd/system/languagetool.service.d/no-network.conf
else
  warn "Skipping the network block (--no-network-block). Ollama and LanguageTool can reach the internet."
fi

systemctl daemon-reload
systemctl enable languagetool >/dev/null 2>&1
systemctl restart ollama languagetool

step "Testing"
for _ in $(seq 1 30); do
  if curl -s -o /dev/null http://127.0.0.1:8081/v2/languages; then break; fi
  sleep 2
done
curl -s -o /dev/null http://127.0.0.1:8081/v2/languages && echo "LanguageTool answers on 127.0.0.1:8081" \
  || warn "LanguageTool didn't answer yet. Check: sudo journalctl -u languagetool -n 30"
curl -s http://127.0.0.1:11434/api/tags | grep -q "\"${MODEL%%:*}" && echo "Ollama has the model $MODEL" \
  || warn "Ollama doesn't list $MODEL. Check: ollama list"
if [[ -f "$HERE/examples/demo_review.docx" ]]; then
  hermit "$HERE/examples/demo_review.docx" --tasks figures --out /tmp/hermit_selftest.html >/dev/null \
    && echo "Self-test (figure check on the demo document) passed"
fi

cat <<EOF

Grammar Hermit is installed.

  Try it:        hermit $HERE/examples/demo_review.docx --doc-type review --out demo_report.html
  All options:   hermit --help
  Word list:     $PREFIX/wordlist.txt (shared), ~/.hermit_words.txt (personal)

To update the model later, temporarily remove the network block:
  sudo rm /etc/systemd/system/ollama.service.d/no-network.conf
  sudo systemctl daemon-reload && sudo systemctl restart ollama
  ollama pull $MODEL
  sudo cp $HERE/systemd/no-network.conf /etc/systemd/system/ollama.service.d/
  sudo systemctl daemon-reload && sudo systemctl restart ollama
EOF
