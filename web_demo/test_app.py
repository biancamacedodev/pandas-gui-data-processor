from io import BytesIO
import unittest
from openpyxl import load_workbook
from app import pipeline, process, export

class TestPipeline(unittest.TestCase):
    def test_default(self):
        original, result, metrics, steps = pipeline()
        self.assertEqual(len(original), 10)
        self.assertEqual(len(result), 8)
        self.assertEqual(metrics["removed"], 2)
        self.assertEqual(metrics["total"], 8060)
        self.assertEqual(result["Pedido"].nunique(), 8)
        self.assertFalse(result.isna().any().any())

    def test_raw(self):
        _, result, metrics, steps = pipeline(duplicates=False, missing=False)
        self.assertEqual(len(result), 10)
        self.assertEqual(metrics["removed"], 0)
        self.assertEqual(steps, [])

    def test_consolidation(self):
        _, result, metrics, _ = pipeline(dataset="all")
        self.assertEqual(metrics["original"], 18)
        self.assertEqual(len(result), 14)
        self.assertEqual(metrics["removed"], 4)
        self.assertEqual(result.Arquivo.nunique(), 2)

    def test_filter(self):
        _, result, metrics, _ = pipeline(category="Acessórios")
        self.assertEqual(len(result),3)
        self.assertEqual(metrics["total"],580)

    def test_group(self):
        _, result, metrics, _ = pipeline(group="Categoria")
        self.assertEqual(len(result),3)
        self.assertEqual(metrics["retained"],8)
        self.assertEqual(result["Registros"].sum(),8)
        self.assertEqual(result["Valor"].sum(),8060)

    def test_json_null(self):
        response = process(duplicates=False, missing=False)
        self.assertIsNone(response["result"][4]["Valor"])

    def test_excel(self):
        response=export()
        workbook=load_workbook(BytesIO(response.body), read_only=True)
        self.assertEqual(workbook.sheetnames,["Dados tratados","Dados originais","Histórico"])
        self.assertEqual(workbook["Dados tratados"].max_row,9)
        self.assertEqual(workbook["Dados originais"].max_row,11)

if __name__ == "__main__":
    unittest.main()
