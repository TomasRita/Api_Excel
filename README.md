# Redmin - Flask Excel API

API Flask para geração de arquivos Excel (.xlsx) dinamicamente.

## Estrutura do projeto

Excel/
├── .gitignore
├── passenger_wsgi.py
├── requirements.txt
└── app/
    ├── __init__.py
    ├── main.py
    ├── routers/
    │   └── excel.py        # Endpoints Excel
    ├── services/
    │   └── excel_service.py # Função build_excel
    └── models/
        └── schemas.py       # Pydantic models

## Instalação

1. Clonar o repositório
```bash
git clone https://github.com/TomasRita/Api_Excel
cd redmin
```

2. Criar e ativar virtualenv
```bash
python -m venv venv
# Windows
venv\Scripts\activate
# Linux/Mac
source venv/bin/activate
```

3. Instalar dependências
```bash
pip install -r requirements.txt
```

## Rodar localmente

```bash
flask run --host=0.0.0.0 --port=8000
```

Acesse: http://127.0.0.1:8000/

## Endpoints

### POST /api/excel/dynamic
Gera Excel a partir de JSON.

**Exemplo JSON:**
```json
{
  "title": "Excel",
  "columns": [{"field":"a","label":"A","group":"original"}],
  "rows": [{"a":"valor1"}]
}
```

## Deploy

- Colocar no servidor (cPanel/AngoWeb)  
- Arquivo de inicialização: passenger_wsgi.py  
- Instalar dependências com requirements.txt  
- Endpoint pronto em /api/excel/dynamic
