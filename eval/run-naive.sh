#!/usr/bin/env bash
# Runs the naive "just call the API" baseline. Prompts for the DeepSeek key without echoing it.
cd "$(dirname "$0")" || exit 1
printf 'DeepSeek API key (hidden): '
IFS= read -rs KEY; echo
for SET in "${@:-team}"; do
  case "$SET" in
    team) L=labels-team.json; O=results-naive-team.json ;;
    dev)  L=labels.json;      O=results-naive-dev.json ;;
    *)    L="labels-$SET.json"; O="results-naive-$SET.json" ;;
  esac
  printf '%s\n' "$KEY" | LABELS="$L" OUT="$O" node naive-baseline.mjs
done
