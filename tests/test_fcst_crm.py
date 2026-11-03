"""Exercise the operational FCST in isolation, without credentials or network."""
from pathlib import Path
import subprocess
import sys
import textwrap
import unittest


class FcstCrmTests(unittest.TestCase):
    def test_crm_aliases_in_excel_and_email_totals(self):
        root = Path(__file__).resolve().parents[1]
        code = textwrap.dedent('''
            import sys
            from pathlib import Path
            from types import ModuleType
            from unittest.mock import patch
            from io import BytesIO
            import pandas as pd
            from openpyxl import load_workbook
            graph = ModuleType("graph_sharepoint")
            graph.GraphSharePointClient = lambda: (_ for _ in ()).throw(AssertionError("Network forbidden"))
            sys.modules["graph_sharepoint"] = graph
            sys.path.insert(0, str(Path.cwd() / "scripts/BUSINESS/12_FCST_BUSINESS"))
            import config
            import crea_report as report
            import crea_report_aggregato as aggregate
            month = config.trova_periodo_gara()[1][0]
            date = pd.Timestamp(year=2026, month=month, day=1)
            owners = ["G.MANDELLI", "CRM", " crm my way ", "CRM MWR", "crm, mwr", "BO", "sconosciuto", None]
            gara = pd.DataFrame({
                "proprietario ordine": owners,
                "stato ordine": ["Attivato"] * 8,
                "data attivazione": [date] * 8,
                "importo totale": [100, 10, 20, 30, 40, 50, 900, 800],
            })
            opp = pd.DataFrame({"proprietario opportunita": ["CRM MY WAY"],
                                "stato opportunita": ["Aperta"],
                                "data chiusura": [date], "importo totale": [70]})
            app = pd.DataFrame({"in carico": ["CRM"], "data": [date]})
            assert report.venditori_presenti((gara, "proprietario ordine")) == ["CRM MWR", "G.MANDELLI"]
            assert len(report.filtra_per_venditore(gara, "proprietario ordine", "CRM MWR")) == 5
            with patch.object(aggregate, "carica_report_venditore") as upload, patch.object(aggregate, "invia_email_programmate") as email:
                aggregate.main(gara, opp, app)
            assert upload.call_count == 1, "CRM must not have a personal report"
            assert upload.call_args.args[0] == "G.MANDELLI"
            values = email.call_args.kwargs
            assert values["actual_mesi"][config.MESI_IT[month]] == 250, values
            assert values["totale_opportunita"] == 70
            wb = load_workbook(BytesIO(upload.call_args.args[2]), data_only=True)
            rows = list(wb["FCST"].values)
            crm = [row for row in rows if "CRM MWR" in row]
            total = [row for row in rows if "TOTALE" in row]
            assert len(crm) == 1 and len(total) == 1
            assert crm[0][2] == 150, crm
            assert total[0][2] == 250, total
            wb.close()
        ''')
        result = subprocess.run([sys.executable, "-B", "-c", code], cwd=root,
                                capture_output=True, text=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
