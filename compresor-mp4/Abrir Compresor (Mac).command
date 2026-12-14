#!/bin/bash
# Doble clic para abrir el Compresor MP4 en macOS.
cd "$(dirname "$0")"
exec python3 "Compresor MP4.pyw" "$@"
