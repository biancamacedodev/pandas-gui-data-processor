"""Stateless web demonstration of the original Pandas/Tkinter project."""
from io import BytesIO
from pathlib import Path
import pandas as pd
from fastapi import FastAPI, Query
from fastapi.responses import FileResponse, Response
from typing import Literal

app = FastAPI(title="Pandas Data Processor — Demo", docs_url=None, redoc_url=None, openapi_url=None)
BASE = Path(__file__).resolve().parent
COLUMNS = ["Pedido", "Produto", "Categoria", "Loja", "Valor"]
JAN = [
    (101, "Notebook", "Eletrônicos", "Centro", 3500),
    (102, "Mouse", "Acessórios", "Centro", 120),
    (102, "Mouse", "Acessórios", "Centro", 120),
    (103, "Monitor", "Eletrônicos", "Praia", 950),
    (104, None, None, "Centro", None),
    (105, "Teclado", "Acessórios", "Praia", 250),
    (106, "Cadeira", "Mobiliário", "Centro", 780),
    (107, "Mesa", "Mobiliário", "Praia", 650),
    (108, "Headset", "Acessórios", "Centro", 210),
    (109, "Tablet", "Eletrônicos", "Praia", 1600),
]
FEB = [
    (201, "Notebook", "Eletrônicos", "Centro", 3900),
    (202, "Mouse", "Acessórios", "Praia", 110),
    (203, "Monitor", "Eletrônicos", "Praia", 1050),
    (204, "Cadeira", "Mobiliário", "Centro", 820),
    (205, "Teclado", "Acessórios", "Centro", 280),
    (205, "Teclado", "Acessórios", "Centro", 280),
    (206, "Mesa", "Mobiliário", "Praia", None),
    (207, "Tablet", "Eletrônicos", "Centro", 1750),
]
Dataset = Literal["jan","feb","all"]
Category = Literal["Todas","Eletrônicos","Acessórios","Mobiliário"]
Group = Literal["none","Categoria","Loja"]

def pipeline(dataset: Dataset = "jan", duplicates: bool = True, missing: bool = True,
             category: Category = "Todas", group: Group = "none"):
    frames = [pd.DataFrame(rows, columns=COLUMNS).assign(Arquivo=name)
              for rows,name in [(JAN,"vendas_jan.xlsx"),(FEB,"vendas_fev.xlsx")]]
    original = pd.concat(frames, ignore_index=True) if dataset == "all" else frames[0 if dataset == "jan" else 1]
    data = original.copy()
    steps = []
    if dataset == "all":
        steps.append({"label":"Consolidação de duas planilhas","removed":0})
    if duplicates:
        before = len(data)
        data = data.drop_duplicates(subset=["Pedido"], keep="first")
        steps.append({"label":"Remoção de pedidos duplicados","removed":before-len(data)})
    if missing:
        before = len(data)
        data = data.dropna(subset=COLUMNS)
        steps.append({"label":"Remoção de registros incompletos","removed":before-len(data)})
    if category != "Todas":
        before = len(data)
        data = data[data["Categoria"] == category]
        steps.append({"label":f"Filtro: {category}","removed":before-len(data)})
    retained = len(data)
    total = float(data["Valor"].sum())
    if group != "none":
        data = data.groupby(group, dropna=False, as_index=False).agg(
            Registros=("Pedido","size"), Valor=("Valor","sum"))
        steps.append({"label":f"Agrupamento por {group.lower()}","removed":0})
    return original, data, {"original":len(original),"retained":retained,
        "removed":len(original)-retained,"total":total, "original_total":float(original["Valor"].sum()),
        "output":len(data)}, steps

def records(df):
    # Convert NaN and NumPy values to standards-compliant JSON primitives.
    return df.astype(object).where(pd.notna(df), None).to_dict(orient="records")

@app.get("/")
def index():
    return FileResponse(BASE / "index.html", media_type="text/html", headers={"Cache-Control":"no-cache"})

@app.get("/api/process")
def process(dataset: Dataset = "jan", duplicates: bool = True, missing: bool = True,
            category: Category = "Todas", group: Group = "none"):
    original, data, metrics, steps = pipeline(dataset, duplicates, missing, category, group)
    return {"original":records(original),"result":records(data),
            "original_columns":list(original.columns),"columns":list(data.columns),
            "metrics":metrics,"steps":steps}

@app.get("/api/export")
def export(dataset: Dataset = "jan", duplicates: bool = True, missing: bool = True,
           category: Category = "Todas", group: Group = "none"):
    original, data, metrics, steps = pipeline(dataset, duplicates, missing, category, group)
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        data.to_excel(writer, sheet_name="Dados tratados", index=False)
        original.to_excel(writer, sheet_name="Dados originais", index=False)
        pd.DataFrame(steps, columns=["label","removed"]).rename(columns={"label":"Transformação","removed":"Linhas removidas"}).to_excel(writer, sheet_name="Histórico", index=False)
    return Response(output.getvalue(), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition":'attachment; filename="vendas_tratadas.xlsx"', "Cache-Control":"no-store"})
