#!/usr/bin/env bash
# Instalador del Portal de consumo Starlink para Ubuntu (22.04 y 24.04).
# Uso:  sudo ./instalar-ubuntu.sh [--red] [--subred 192.168.1.0/24] [--puerto 8080] [--sin-preguntas]
#   --red             permite que otras PCs de la red abran el portal (HOST=0.0.0.0)
#   --subred X        abre el puerto en el firewall (ufw) solo para esa red, por ejemplo 192.168.1.0/24
#   --puerto N        puerto del portal (por defecto 8080)
#   --sin-preguntas   no pregunta nada (usa solo las opciones indicadas)
# Se puede volver a ejecutar para actualizar: no toca configuracion.txt, las bases de datos ni los informes.

set -euo pipefail

DESTINO="${PORTAL_DESTINO:-/opt/portal-starlink}"
USUARIO="starlink"
SERVICIO="portal-starlink"
ORIGEN="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

PERMITIR_RED=""
SUBRED=""
PUERTO=""
PREGUNTAR=1
while [ $# -gt 0 ]; do
  case "$1" in
    --red) PERMITIR_RED=1 ;;
    --subred) SUBRED="${2:-}"; shift ;;
    --puerto) PUERTO="${2:-}"; shift ;;
    --sin-preguntas) PREGUNTAR=0 ;;
    -h|--help) sed -n 2,10p "$0"; exit 0 ;;
    *) echo "Opción desconocida: $1"; exit 1 ;;
  esac
  shift
done

paso() { printf '\n==> %s\n' "$1"; }

if [ "$(id -u)" -ne 0 ]; then
  echo "Este instalador necesita permisos de administrador."
  echo "Ejecútalo así:  sudo ./instalar-ubuntu.sh"
  exit 1
fi

[ -f "$ORIGEN/servidor.py" ] || { echo "No encuentro servidor.py junto al instalador. Ejecútalo desde la carpeta descomprimida."; exit 1; }

if [ -r /etc/os-release ]; then
  . /etc/os-release
  case "${ID:-}" in ubuntu|debian) ;; *) echo "Aviso: este instalador está pensado para Ubuntu y detecté ${PRETTY_NAME:-otro sistema}. Sigo de todos modos." ;; esac
fi

# ---- Preguntas (solo si hay una terminal y no se pidió lo contrario)
if [ "$PREGUNTAR" = 1 ] && [ -t 0 ]; then
  if [ -z "$PERMITIR_RED" ]; then
    read -r -p "¿Permitir que otras PCs de la red abran el portal? [s/N] " r
    case "$r" in s|S|si|SI|Sí|sí) PERMITIR_RED=1 ;; esac
  fi
  if [ -n "$PERMITIR_RED" ] && [ -z "$SUBRED" ]; then
    read -r -p "Red interna que podrá entrar (ejemplo 192.168.1.0/24, vacío para no tocar el firewall): " SUBRED
  fi
fi
if [ -n "$SUBRED" ] && [ -z "$PERMITIR_RED" ]; then PERMITIR_RED=1; fi
if [ -n "$PUERTO" ] && ! [[ "$PUERTO" =~ ^[0-9]+$ ]]; then echo "El puerto debe ser un número."; exit 1; fi

# ---- Python
paso "Comprobando Python 3"
if ! python3 -c 'import sqlite3, ssl, http.server' >/dev/null 2>&1; then
  echo "Falta Python 3 completo. Instalándolo con apt..."
  apt-get update -qq
  DEBIAN_FRONTEND=noninteractive apt-get install -y python3
fi
PYV="$(python3 -c 'import sys; print("%d.%d" % sys.version_info[:2])')"
python3 -c 'import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)' || { echo "Se necesita Python 3.10 o más nuevo (hay $PYV). Usa Ubuntu 22.04 o 24.04."; exit 1; }
echo "Python $PYV listo."

# ---- Usuario del servicio
paso "Preparando el usuario del servicio ($USUARIO)"
if ! id -u "$USUARIO" >/dev/null 2>&1; then
  useradd --system --home-dir "$DESTINO" --shell /usr/sbin/nologin "$USUARIO"
  echo "Usuario creado."
else
  echo "Ya existía."
fi

# ---- Archivos
paso "Copiando el portal a $DESTINO"
mkdir -p "$DESTINO"
for f in servidor.py informe.py caidas.py index.html ayuda.html LEEME.txt LEEME-UBUNTU.txt configuracion.ejemplo.txt; do
  if [ -f "$ORIGEN/$f" ]; then install -m 644 "$ORIGEN/$f" "$DESTINO/$f"; fi
done
install -m 755 "$ORIGEN/iniciar.sh" "$DESTINO/iniciar.sh"
rm -rf "$DESTINO/xlsxwriter"
cp -a "$ORIGEN/xlsxwriter" "$DESTINO/xlsxwriter"
mkdir -p "$DESTINO/fuentes"
cp -a "$ORIGEN/fuentes/." "$DESTINO/fuentes/"   # se mezcla: no borra fuentes que hayas agregado

# ---- Configuración
paso "Configuración"
CONFIG="$DESTINO/configuracion.txt"
if [ ! -f "$CONFIG" ]; then
  cp "$DESTINO/configuracion.ejemplo.txt" "$CONFIG"
  echo "Creé configuracion.txt a partir del ejemplo."
  NUEVA_CONFIG=1
else
  echo "Ya existe configuracion.txt: no lo toco."
  NUEVA_CONFIG=""
fi
poner_valor() {  # poner_valor CLAVE VALOR  -> deja una sola línea CLAVE=VALOR en configuracion.txt
  sed -i "/^[[:space:]]*#\?[[:space:]]*$1=/d" "$CONFIG"
  printf '%s=%s\n' "$1" "$2" >> "$CONFIG"
}
if [ -n "$PERMITIR_RED" ]; then poner_valor HOST 0.0.0.0; echo "Acceso desde la red: activado (HOST=0.0.0.0)."; fi
if [ -n "$PUERTO" ]; then poner_valor PUERTO "$PUERTO"; fi

mkdir -p "$DESTINO/informes"
chown -R "$USUARIO:$USUARIO" "$DESTINO"
chmod 600 "$CONFIG"
chmod 750 "$DESTINO"

# ---- Servicio systemd
if [ -d /run/systemd/system ]; then
  paso "Creando el servicio $SERVICIO"
  cat > "/etc/systemd/system/$SERVICIO.service" <<UNIDAD
[Unit]
Description=Portal de consumo Starlink
After=network-online.target
Wants=network-online.target

[Service]
Type=simple
User=$USUARIO
Group=$USUARIO
WorkingDirectory=$DESTINO
ExecStart=/usr/bin/python3 $DESTINO/servidor.py
Restart=always
RestartSec=5
Environment=ABRIR_NAVEGADOR=0
Environment=PYTHONUNBUFFERED=1
Environment=PYTHONDONTWRITEBYTECODE=1
# Medidas de seguridad: el servicio solo puede escribir en su propia carpeta
NoNewPrivileges=true
PrivateTmp=true
ProtectSystem=strict
ProtectHome=true
ReadWritePaths=$DESTINO

[Install]
WantedBy=multi-user.target
UNIDAD
  systemctl daemon-reload
  systemctl enable "$SERVICIO" >/dev/null
  systemctl restart "$SERVICIO"
  sleep 2
  if systemctl is-active --quiet "$SERVICIO"; then
    echo "Servicio activo. Arrancará solo cada vez que se encienda el servidor."
  else
    echo "El servicio no arrancó. Mira el motivo con:  sudo journalctl -u $SERVICIO -n 30 --no-pager"
  fi
else
  paso "Aviso"
  echo "Este sistema no usa systemd, así que no creé el servicio."
  echo "Para correrlo a mano:  sudo -u $USUARIO $DESTINO/iniciar.sh"
fi

# ---- Firewall
PUERTO_REAL="$(grep -E '^[[:space:]]*PUERTO=' "$CONFIG" | tail -1 | cut -d= -f2 | tr -d '[:space:]' || true)"
PUERTO_REAL="${PUERTO_REAL:-8080}"
LINEA_PREFIJO="$(grep -E '^[[:space:]]*PREFIJO=' "$CONFIG" | tail -1 || true)"
if [ -n "$LINEA_PREFIJO" ]; then PREFIJO_REAL="$(printf '%s' "$LINEA_PREFIJO" | cut -d= -f2 | tr -d '[:space:]')"; else PREFIJO_REAL="/starlink"; fi
if [ -n "$SUBRED" ]; then
  paso "Firewall"
  if command -v ufw >/dev/null 2>&1; then
    ufw allow from "$SUBRED" to any port "$PUERTO_REAL" proto tcp >/dev/null
    echo "Regla creada: el puerto $PUERTO_REAL queda abierto solo para $SUBRED."
    if ufw status | grep -q "inactive"; then
      echo "Nota: ufw está desactivado, así que la regla todavía no filtra nada. No lo activé yo para no cortarte el acceso SSH."
      echo "      Si quieres activarlo, primero permite SSH:  sudo ufw allow OpenSSH  y luego  sudo ufw enable"
    fi
  else
    echo "ufw no está instalado: no pude crear la regla. Instálalo con  sudo apt install ufw  o configura el firewall que uses."
  fi
fi

IP="$(hostname -I 2>/dev/null | awk '{print $1}')"
cat <<FIN

==========================================================
 Instalación terminada
==========================================================
 Carpeta del portal:  $DESTINO
 Dirección:           http://${IP:-IP-DEL-SERVIDOR}:$PUERTO_REAL$PREFIJO_REAL/
FIN
if [ -n "$NUEVA_CONFIG" ]; then
cat <<FIN

 SIGUIENTE PASO (el portal está en modo demo hasta hacerlo):
   1) sudo nano $CONFIG
   2) Escribe tu Client ID y tu Client Secret de Starlink (escríbelos ahí, no los compartas por chat ni correo).
   3) Guarda con Ctrl+O, Enter y sal con Ctrl+X.
   4) sudo systemctl restart $SERVICIO
FIN
fi
cat <<FIN

 Comandos útiles:
   sudo systemctl status $SERVICIO        ver si está corriendo
   sudo journalctl -u $SERVICIO -f        ver el registro en vivo (Ctrl+C para salir)
   sudo systemctl restart $SERVICIO       reiniciar
 Más detalles en LEEME-UBUNTU.txt
FIN
