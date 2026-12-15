#!/usr/bin/env bash
# Arranca el portal a mano (en primer plano). Para dejarlo fijo en un servidor usa instalar-ubuntu.sh.
cd "$(dirname "${BASH_SOURCE[0]}")" || exit 1
export ABRIR_NAVEGADOR="${ABRIR_NAVEGADOR:-0}"
exec python3 servidor.py
