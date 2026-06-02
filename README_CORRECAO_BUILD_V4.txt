CORREÇÃO V4 BUILD FIX - By Maicon

O erro do GitHub Actions aparecia somente no final genérico do Buildozer:
"Buildozer failed to execute the last command".
A causa mais provável pelo log é o ambiente do GitHub usando Python novo demais.
Buildozer/python-for-android costuma falhar com Python 3.13.

Correções aplicadas:
1. Workflow agora fixa Python 3.10 com actions/setup-python@v5.
2. Buildozer/Cython/setuptools/virtualenv foram travados em versões estáveis.
3. Cache antigo .buildozer/bin é apagado antes do build.
4. Workflow agora envia build-logs como artifact mesmo se falhar.
5. buildozer.spec ficou mais conservador para Android.
6. Mantidas as funções: abrir PDF, escolher pasta, gerar consumo, conferir OC, PDF faltantes, PDF sobras e Excel.

Como usar:
- Suba este projeto para novo repositório.
- Vá em Actions > Build APK - Express Consumo OC > Run workflow.
- Se falhar, baixe o artifact build-logs e envie o arquivo buildozer_full.log.
