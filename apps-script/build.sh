#!/bin/sh
# Builds the single file momo pastes into Apps Script: our code + the QR library.
cd "$(dirname "$0")"
{ cat src/main.gs; printf '\n\n/* ======== QR code library (qrcode-generator by Kazuhiko Arase, MIT licence). Do not edit. ======== */\n'; cat ../qrcode.js; } > Code.gs
