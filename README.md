# Express Consumo OC APK - By Maicon

Versão corrigida para GitHub Actions/Buildozer.

## Correção principal
Esta versão removeu dependências pesadas que quebravam o APK Android:
- pandas
- numpy
- reportlab
- pdfplumber

Substituições compatíveis com Android:
- pypdf para leitura dos PDFs
- fpdf2 para gerar PDFs
- openpyxl para gerar Excel

## Funções
- Abrir PDF do analítico pelo seletor do Android
- Escolher pasta de saída
- Gerar consumo semanal
- Conferir Ordem de Compra
- Gerar relatório PDF de itens faltantes
- Gerar relatório PDF de sobras/excedentes
- Gerar Excel de conferência
- Rodapé dos PDFs: data - By Maicon

## GitHub Actions
Entre em Actions > Build APK - Express Consumo OC > Run workflow.

## Observação
Use sempre PDFs originais do sistema Teknisa, não foto/print do PDF.
