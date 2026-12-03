#!/usr/bin/env bash
set -e
# Script para publicar el repositorio en GitHub y disparar el DOI automático en Zenodo
# Requisitos: git instalado, cuenta GitHub conectada a Zenodo (https://zenodo.org/account/settings/github/)

REPO_URL="${1:-https://github.com/japarravalencia/ipml-hydrological-sd.git}"
git init -b main
git add .
git commit -m "Release v1.0.0: IPML + System Dynamics model, data, verification suite, and web simulator"
git remote remove origin 2>/dev/null || true
git remote add origin "$REPO_URL"
git push -u origin main
git tag -a v1.0.0 -m "v1.0.0 — Environmental Modelling & Software submission archive"
git push origin v1.0.0
echo ""
echo "✅ Repositorio y tag v1.0.0 publicados en GitHub."
echo "➡️  Paso 1 (Simulador vivo): En GitHub > Settings > Pages > selecciona Branch: main y Folder: /docs."
echo "➡️  Paso 2 (DOI Zenodo): Activa este repo en https://zenodo.org/account/settings/github/ y crea el Release v1.0.0 en GitHub."
