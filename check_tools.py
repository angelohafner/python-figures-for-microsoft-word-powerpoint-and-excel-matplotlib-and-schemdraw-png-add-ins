"""Run with python check_tools.py. No Office installation needed."""
from pathlib import Path
import ast
import runpy
import tempfile
import unittest
import zipfile

tools = runpy.run_path(str(Path(__file__).resolve().parent / "app" / "figure_tools.py"))
process = tools["process"]


class DataTests(unittest.TestCase):
    def test_parameters(self):
        code = "# µΩ\nR, C = 1000, 100e-6\nα = -2.5 # gain\nx = 1+2\ndef f():\n    y = 3\n"
        params = process(dict(op="params", code=code))
        self.assertEqual([p[0] for p in params], ["R", "C", "α"])
        self.assertEqual(process(dict(op="apply", code=code, values=["2000", "1e-6", "0,5"])),
                         code.replace("1000", "2000").replace("100e-6", "1e-6").replace("-2.5", "0.5"))
        for bad in ["nan", "1e309", "int(3)", "1; print(1)"]:
            with self.assertRaises(ValueError):
                process(dict(op="apply", code=code, values=[bad, "2", "1"]))

    def test_format(self):
        source = "x = 'abc  '   \nif x:\n\tprint(x)   \n"
        self.assertEqual(process(dict(op="format", code=source)), "x = 'abc  '\nif x:\n        print(x)\n")

    def test_table(self):
        source = '"""Plot"""\nfrom __future__ import annotations\nprint(DATA)\n'
        rows = [["t", "Tensão"], ["0", "3,25"], ["1", "x');raise Exception()#"]]
        result = process(dict(op="embed", code=source, rows=rows))
        self.assertEqual(len(ast.parse(result).body), 4)
        self.assertEqual(process(dict(op="table", code=result))[1:], [["0", "3.25"], rows[2]])
        rows[2][1] = "4"
        result = process(dict(op="embed", code=result, rows=rows))
        self.assertEqual(result.count("DATA ="), 1)
        self.assertEqual(process(dict(op="table", code=result))[2], ["1", "4"])
        self.assertIn("ax.plot", process(dict(op="plot", rows=rows)))
        with self.assertRaises(ValueError):
            process(dict(op="embed", code=source, rows=[["x", "y"], ["1", "a"*20000]]))

    def test_csv(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "arquivo.csv"
            p.write_text('Time;Tensão\n0;1,2\n1;"A; B"\n', encoding="utf-8-sig")
            rows = process(dict(op="import", path=p))
            self.assertEqual(rows, [["Time", "Tensão"], ["0", "1,2"], ["1", "A; B"]])
            self.assertIn("[0, 1.2]", process(dict(op="plot", rows=rows)))
            p.write_text('x,y\n1,2\n', encoding="utf8")
            self.assertEqual(process(dict(op="import", path=p))[1], ["1", "2"])

    def test_excel(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "planilha.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                z.writestr("xl/workbook.xml", '<book xmlns:r="rel"><sheet name="Ensaio" r:id="r2"/></book>')
                z.writestr("xl/_rels/workbook.xml.rels",
                           '<rels><r Id="r2" Type="a/worksheet" Target="worksheets/test.xml"/></rels>')
                z.writestr("xl/sharedStrings.xml", "<sst><si><t>Tempo</t></si></sst>")
                z.writestr("xl/worksheets/test.xml", """
<worksheet><sheetData>
<row><c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr"><is><t>Volts</t></is></c></row>
<row><c r="A2"><v>0</v></c><c r="B2"><f>2+2</f><v>4</v></c></row>
</sheetData></worksheet>""")
            self.assertEqual(process(dict(op="import", path=p, index=-1)), ["Ensaio"])
            self.assertEqual(process(dict(op="import", path=p)), [["Tempo", "Volts"], ["0", "4"]])


if __name__ == "__main__":
    unittest.main()
