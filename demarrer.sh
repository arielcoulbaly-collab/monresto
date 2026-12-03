#!/usr/bin/env bash
# Démarrage de MonResto+ sur un serveur (sans Docker). Prérequis : Node.js 22.13 ou plus récent.
cd "$(dirname "$0")"
export NODE_ENV=production TZ=Africa/Abidjan HOST="${HOST:-0.0.0.0}" PORT="${PORT:-3000}"
export DATA_DIR="${DATA_DIR:-$PWD/data}"; mkdir -p "$DATA_DIR"
[ -f .env ] && { set -a; . ./.env; set +a; }
node charger-plats.js; node ajouter-plats-v2.js; node riz-sans-stock.js   # sans effet s'ils ont déjà tourné ou si la base n'existe pas encore
exec node server.js
