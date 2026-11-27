#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "${BASH_SOURCE[0]}")/.."
umask 077

key=.certs/localhost-key.pem
cert=.certs/localhost.pem
if [[ -e "$key" || -e "$cert" ]]; then
  if [[ ! -f "$key" || ! -f "$cert" ]]; then
    printf '%s\n' 'Der skal være både en nøgle og et certifikat i .certs/.' >&2
    exit 1
  fi
  openssl x509 -in "$cert" -checkend 0 -noout
else
  mkdir -p .certs
  staging=$(mktemp -d .certs/localhost.XXXXXX)
  trap 'rm -rf -- "$staging"' EXIT
  MSYS2_ARG_CONV_EXCL='/CN=' openssl req -x509 -newkey rsa:2048 -nodes -sha256 -days 30 \
    -subj '/CN=localhost' -addext 'subjectAltName=DNS:localhost,IP:127.0.0.1' \
    -keyout "$staging/localhost-key.pem" -out "$staging/localhost.pem"
  mv -- "$staging/localhost-key.pem" "$key"
  mv -- "$staging/localhost.pem" "$cert"
fi
if [[ ! -e .env ]]; then
  cp .env.example .env
fi
