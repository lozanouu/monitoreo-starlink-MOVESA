#!/usr/bin/env bash
# Quita el servicio del Portal Starlink.
# Uso:  sudo ./desinstalar-ubuntu.sh [--borrar-datos]
# Sin opciones deja la carpeta /opt/portal-starlink (configuración, bases de datos e informes) por si la necesitas.
set -euo pipefail
DESTINO="${PORTAL_DESTINO:-/opt/portal-starlink}"
SERVICIO="portal-starlink"
[ "$(id -u)" -eq 0 ] || { echo "Ejecútalo así:  sudo ./desinstalar-ubuntu.sh"; exit 1; }
if [ -d /run/systemd/system ] && [ -f "/etc/systemd/system/$SERVICIO.service" ]; then
  systemctl disable --now "$SERVICIO" 2>/dev/null || true
  rm -f "/etc/systemd/system/$SERVICIO.service"
  systemctl daemon-reload
  echo "Servicio eliminado."
else
  echo "No encontré el servicio instalado."
fi
if [ "${1:-}" = "--borrar-datos" ]; then
  read -r -p "Esto borra $DESTINO con las bases de datos y los informes. ¿Seguro? Escribe BORRAR para confirmar: " r
  if [ "$r" = "BORRAR" ]; then rm -rf "$DESTINO"; echo "Carpeta borrada."; else echo "Cancelado: no borré nada."; fi
else
  echo "La carpeta $DESTINO se conservó (con tus datos). Para borrarla:  sudo ./desinstalar-ubuntu.sh --borrar-datos"
fi
