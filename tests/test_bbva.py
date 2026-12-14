import os
from pathlib import Path

from openpyxl import Workbook
from ofxstatement.ui import UI

from ofxstatement_bbva_2.bbva import BBVAPlugin


def test_bbva() -> None:
    plugin = BBVAPlugin(UI(), {})
    here = os.path.dirname(__file__)
    sample_filename = os.path.join(here, "sample-statement.csv")

    parser = plugin.get_parser(sample_filename)
    statement = parser.parse()

    assert statement is not None


def _write_bbva_xlsx(path: Path, rows: list[list[object]]) -> Path:
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(
        [
            "Data valuta",
            "Data",
            "Parola chiave",
            "Movimento",
            "Importo",
            "Valuta",
            "Disponibile",
            "Osservazioni",
        ]
    )
    for row in rows:
        ws.append(row)
    wb.save(path)
    return path


def test_memo_preserves_osservazioni_when_populated(tmp_path: Path) -> None:
    xlsx = _write_bbva_xlsx(
        tmp_path / "bbva_old.xlsx",
        [
            [
                "06/10/2026",
                "06/10/2026",
                "Amazon                   luxembourg   lu",
                "Pagamento con carta",
                -34.73,
                "EUR",
                1000.00,
                "5179090009580809 AMAZON                   LUXEMBOURG   LU",
            ]
        ],
    )
    stmt = BBVAPlugin(UI(), {"language": "it"}).get_parser(str(xlsx)).parse()
    assert len(stmt.lines) == 1
    assert (
        stmt.lines[0].memo
        == "[(Pagamento con carta)-(Pagamento con carta)] "
        "5179090009580809 AMAZON                   LUXEMBOURG   LU"
    )


def test_memo_falls_back_to_parola_chiave_when_osservazioni_empty(
    tmp_path: Path,
) -> None:
    xlsx = _write_bbva_xlsx(
        tmp_path / "bbva_new.xlsx",
        [
            [
                "14/12/2026",
                "14/12/2026",
                "Amazon                   luxembourg   lu",
                "Pagamento con carta",
                -16.58,
                "EUR",
                15840.03,
                "",
            ],
            [
                "12/12/2026",
                "12/12/2026",
                "Ipertriscount            roma         it",
                "Pagamento con carta",
                -82.93,
                "EUR",
                15856.61,
                None,
            ],
        ],
    )
    stmt = BBVAPlugin(UI(), {"language": "it"}).get_parser(str(xlsx)).parse()
    assert [sl.memo for sl in stmt.lines] == [
        "[(Pagamento con carta)-(Pagamento con carta)] Amazon luxembourg lu",
        "[(Pagamento con carta)-(Pagamento con carta)] Ipertriscount roma it",
    ]


def test_memo_does_not_duplicate_type_source_from_parola_chiave(
    tmp_path: Path,
) -> None:
    xlsx = _write_bbva_xlsx(
        tmp_path / "bbva_xfer.xlsx",
        [
            [
                "11/12/2026",
                "11/12/2026",
                "Bonifico eseguito",
                "Trasferimento familiare",
                -200.00,
                "EUR",
                15939.54,
                None,
            ]
        ],
    )
    stmt = BBVAPlugin(UI(), {"language": "it"}).get_parser(str(xlsx)).parse()
    assert len(stmt.lines) == 1
    assert stmt.lines[0].memo == "[(Bonifico eseguito)-(Trasferimento familiare)] "

