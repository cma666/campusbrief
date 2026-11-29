#!/usr/bin/env bash
# Runs the 100-email evaluation. Prompts for the DeepSeek key without echoing it.
cd "$(dirname "$0")" || exit 1
if [ -z "$DEEPSEEK_API_KEY" ]; then
  printf 'DeepSeek API key (hidden): '
  IFS= read -rs KEY; echo
  printf '%s\n' "$KEY" | LABELS="${LABELS:-labels.json}" OUT="${OUT:-results.json}" node run-eval.mjs
else
  node run-eval.mjs
fi
