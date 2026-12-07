name: Bot Monedas Ganadoras

on:
  schedule:
    - cron: "55 2 * * *"
    - cron: "5 3 * * *"
  workflow_dispatch:
    inputs:
      forzar_semanal:
        description: "Forzar reporte semanal y auditoría (1 = sí)"
        required: false
        default: "0"

permissions:
  contents: write

jobs:
  run-ganadoras:
    runs-on: ubuntu-latest
    steps:
      - name: Checkout repositorio
        uses: actions/checkout@v4
        with:
          fetch-depth: 0

      - name: Configurar Python
        uses: actions/setup-python@v5
        with:
          python-version: "3.11"

      - name: Instalar dependencias
        run: |
          python -m pip install --upgrade pip
          pip install requests matplotlib openpyxl

      - name: Ejecutar bot monedas ganadoras
        env:
          TELEGRAM_BOT_TOKEN: ${{ secrets.TELEGRAM_BOT_TOKEN }}
          TELEGRAM_CHAT_ID: ${{ secrets.TELEGRAM_CHAT_ID }}
          TOPIC_ID_GANADORAS: ${{ secrets.TOPIC_ID_GANADORAS }}
          TOPIC_ID_CENTRAL: ${{ secrets.TOPIC_ID_CENTRAL }}
          FORZAR_SEMANAL: ${{ github.event.inputs.forzar_semanal }}
        run: |
          python bot_ganadoras.py

      - name: Guardar cambios en repositorio
        run: |
          git config --local user.email "action@github.com"
          git config --local user.name "GitHub Action"
          git add -A
          if ! git diff --staged --quiet; then
            git commit -m "chore(ganadoras): actualizar archivo unificado, comparativa y trazabilidad"
          fi
          git pull --rebase origin main || true
          git push
