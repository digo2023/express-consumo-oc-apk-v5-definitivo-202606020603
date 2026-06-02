EXPRESS CONSUMO OC APK - V5 BUILD FIX DEFINITIVO

Correção aplicada após análise do buildozer_full.log.

Erro real encontrado:
Python/remote_debug.h: error: call to undeclared function preadv/pwritev

Causa:
O python-for-android mais novo estava tentando compilar Python 3.14 com android.ndk_api=23.
Nessa combinação, o Android NDK não declara preadv/pwritev e o build quebra.

Correções:
1. python-for-android travado em 2024.01.21.
2. android.minapi e android.ndk_api aumentados para 26.
3. android.ndk fixado em 25b.
4. Cache antigo do Buildozer removido no workflow.
5. Projeto continua sem pandas/numpy/reportlab/pdfplumber.

Comandos Termux:
cd /storage/emulated/0/Download
rm -rf express_consumo_oc_apk_v5_buildfix_definitivo_by_maicon
unzip -o express_consumo_oc_apk_v5_buildfix_definitivo_by_maicon.zip -d express_consumo_oc_apk_v5_buildfix_definitivo_by_maicon
cd /storage/emulated/0/Download/express_consumo_oc_apk_v5_buildfix_definitivo_by_maicon
git config --global --add safe.directory /storage/emulated/0/Download/express_consumo_oc_apk_v5_buildfix_definitivo_by_maicon
git init
git branch -M main
git add .
git commit -m "App Express Consumo OC V5 build fix definitivo By Maicon"
REPO="express-consumo-oc-apk-v5-definitivo-$(date +%Y%m%d%H%M)"
gh repo create "$REPO" --public --source=. --remote=origin --push
