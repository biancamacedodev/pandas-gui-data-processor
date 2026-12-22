# Pandas Data Processor — demonstração web

Extensão demonstrativa do aplicativo desktop Tkinter, sem alterar o código original.
A interface web consulta a API FastAPI, que realiza as transformações com Pandas
e exportação Excel com OpenPyXL. Duas bases fictícias permitem comparar antes/depois,
remover duplicados por pedido, remover incompletos, filtrar categorias, agrupar por
categoria ou loja e consolidar os arquivos.

## Rodar localmente

```bash
cd web_demo
python -m venv .venv
# ative o ambiente virtual
pip install -r requirements.txt
python -m uvicorn app:app --reload
```

Abra http://127.0.0.1:8000. A API não recebe uploads nem persiste registros,
não usa credenciais e não depende da API Oliva. Os dados são fictícios.
A exportação inclui abas de dados tratados, dados originais e histórico.
O agrupamento não conta como remoção de registros.

## Testes

```bash
python -m unittest discover -v
```
