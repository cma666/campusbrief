#!/usr/bin/env bash
set -eu
cd "$(dirname "$0")"
umask 077
fail() { printf '\n%s\n' "$1" >&2; exit 1; }
case "$(uname -s)" in
 Darwin) platform=mac ;;
 MINGW*|MSYS*) platform=windows ;;
 *) fail 'Use Terminal on macOS or Git Bash on Windows.' ;;
esac
# Finder can launch with a smaller PATH than an interactive terminal.
if [[ "$platform" == mac ]]; then
 for node_dir in /opt/homebrew/bin /usr/local/bin "$HOME/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/bin"; do
  if [[ -x "$node_dir/node" ]]; then PATH="$PATH:$node_dir"; fi
 done
 export PATH
fi
command -v node >/dev/null && node -e 'process.exit(Number(process.versions.node.split(".")[0])>=20?0:1)' || fail 'Install Node.js 20 or later and reopen the terminal.'
command -v openssl >/dev/null || fail 'OpenSSL is required. On Windows, start from Git Bash.'
if [[ ! -d certs ]]; then
 temp_certs=$(mktemp -d './.certs.XXXXXXXX')
 trap 'rm -f "$temp_certs"/{ca.key,ca.crt,ca.srl,localhost.key,localhost.csr,localhost.crt}; rmdir "$temp_certs" 2>/dev/null || true' EXIT
 openssl req -x509 -newkey rsa:2048 -nodes -days 90 -keyout "$temp_certs/ca.key" -out "$temp_certs/ca.crt" -config tools/localhost.cnf -extensions root_ext
 MSYS2_ARG_CONV_EXCL='/CN=' openssl req -new -newkey rsa:2048 -nodes -keyout "$temp_certs/localhost.key" -out "$temp_certs/localhost.csr" -subj '/CN=localhost'
 openssl x509 -req -in "$temp_certs/localhost.csr" -CA "$temp_certs/ca.crt" -CAkey "$temp_certs/ca.key" -set_serial "0x$(openssl rand -hex 16)" -out "$temp_certs/localhost.crt" -days 90 -extfile tools/localhost.cnf -extensions server_ext
 openssl verify -CAfile "$temp_certs/ca.crt" "$temp_certs/localhost.crt"
 rm "$temp_certs/ca.key" "$temp_certs/localhost.csr"
 mkdir certs
 mv "$temp_certs"/{ca.crt,localhost.key,localhost.crt} certs/
fi
openssl verify -CAfile certs/ca.crt certs/localhost.crt >/dev/null && [[ -s certs/localhost.key ]] || fail 'The local certificate is invalid or expired. See README.txt for renewal steps.'
if [[ ! -f certs/.trusted || ${1:-} == --trust ]]; then
 printf '\nTrust this locally generated CampusBrief certificate for localhost in your user account? Type yes to continue: '
 IFS= read -r answer && [[ "$answer" == yes ]] || fail 'Trust settings were not changed. Run the launcher again when ready.'
 if [[ "$platform" == mac ]]; then
  security add-trusted-cert -r trustRoot -p ssl -k "$HOME/Library/Keychains/login.keychain-db" certs/ca.crt
 else
  MSYS2_ARG_CONV_EXCL='*' certutil.exe -user -addstore Root "$(cygpath -w "$PWD/certs/ca.crt")"
 fi
 touch certs/.trusted
fi
printf '\nChecking the local service...\n'
if node -e 'const s=require("node:net").connect(3444,"127.0.0.1");s.once("connect",()=>{s.end();process.exit(0)});s.once("error",()=>process.exit(1))'; then
 fail 'Port 3444 is in use. If CampusBrief is already running, return to Outlook. To change keys, stop the original service first.'
fi
printf 'Keep this window open. Select your messages in Outlook and open CampusBrief Selection Brief. Press Ctrl+C to stop.\n'
if [[ -n ${DEEPSEEK_API_KEY:-} || -n ${CAMPUSBRIEF_DEEPSEEK_API_KEY:-} ]]; then
 exec node server.mjs
fi
printf 'Enter your DeepSeek API key (hidden), then press Return: '
IFS= read -rs brief_key || exit 1
printf '\n'
[[ -n "$brief_key" ]] || fail 'No API key supplied. Run the launcher again to enable AI briefs.'
printf '%s\n' "$brief_key" | node server.mjs --key-stdin
