# Cuidado Materno — Gerador de PDF
## Isa Bonfiglioli | Nutrição Gestacional

### Instalação
```bash
pip install -r requirements.txt
```

### Iniciar a Interface Web
```bash
python server.py
```
Acesse: http://localhost:5000

### Usar pela Linha de Comando (com Excel)
```bash
python gerar_pdf.py --xlsx Cuidado_Materno_Template.xlsx --id PAC001
```

### Estrutura
```
assets/
  capa_template.pdf   ← capa da Isa (não altere)
  logo_transparent.png
web/
  index.html          ← interface web
pdfs/                 ← PDFs gerados ficam aqui
gerar_pdf.py          ← gerador de PDF
server.py             ← servidor Flask
requirements.txt
```
