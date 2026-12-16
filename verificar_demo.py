"""Verifica el libro ficticio del portafolio sin Excel ni dependencias."""
import argparse
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import posixpath
import sys
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZipFile

SHEETS = ("Resumen", "Movimientos", "Trazabilidad", "Origen Ventas", "Origen Gastos")
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def require(ok, message):
    if not ok:
        raise ValueError(message)


def cells(archive, path, strings):
    result = {}
    for row in ET.fromstring(archive.read(path)).findall(".//{*}row"):
        values = {}
        for cell in row.findall("{*}c"):
            value = cell.findtext("{*}v")
            if cell.get("t") == "inlineStr":
                value = "".join(t.text or "" for t in cell.findall(".//{*}t"))
            elif cell.get("t") == "s":
                value = strings[int(value)]
            if value is not None:
                address = cell.attrib["r"]
                values[address.rstrip("0123456789")] = value
        if values:
            result[int(row.attrib["r"])] = values
    return result


def audit(path):
    with ZipFile(path) as archive:
        require(sum(entry.file_size for entry in archive.infolist()) <= 2_000_000,
                "el libro supera el tamaño razonable de este ejemplo")
        wb = ET.fromstring(archive.read("xl/workbook.xml"))
        relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {r.attrib["Id"]: r.attrib["Target"] for r in relationships}
        sheets = {s.attrib["name"]: targets[s.attrib[REL]]
                  for s in wb.findall(".//{*}sheet")}
        require(set(sheets) == set(SHEETS), "no coinciden los nombres de las cinco hojas")
        strings = []
        if "xl/sharedStrings.xml" in archive.namelist():
            entries = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            strings = ["".join(t.text or "" for t in si.findall(".//{*}t")) for si in entries]
        tabs = {name: cells(archive, posixpath.normpath(posixpath.join("xl", target))
                            if not target.startswith("/") else target.lstrip("/"), strings)
                for name, target in sheets.items()}

    sources = {}
    expected_movement = {}
    expected_trace = {}
    cases = {}
    for source, count, kind, fmt in (
        ("Ventas", 6, "Ingreso", "%Y-%m-%d"), ("Gastos", 4, "Gasto", "%d/%m/%Y")
    ):
        rows = {n: r for n, r in tabs["Origen " + source].items() if n > 1}
        require(len(rows) == count, f"Origen {source}: se esperaban {count} filas")
        sources[source] = len(rows)
        seen = set()
        for n, row in sorted(rows.items()):
            ident, raw_date, concept, raw_amount = (row[c] for c in "ABCD")
            fingerprint = (ident, raw_date, concept, raw_amount)
            problems = []
            try:
                day = datetime.strptime(raw_date, fmt).date()
            except ValueError:
                problems.append("fecha inválida")
            try:
                amount = Decimal(raw_amount)
                if not amount.is_finite():
                    raise InvalidOperation()
            except InvalidOperation:
                problems.append("importe inválido")
            if problems:
                state = "Revisar"
                cases[(source, n)] = ", ".join(problems)
            elif fingerprint in seen:
                state = "Duplicado"
                cases[(source, n)] = "copia exacta"
            else:
                require(ident not in expected_movement, f"ID incluido repetido: {ident}")
                state = "Incluido"
                expected_movement[ident] = (
                    str((day - date(1899, 12, 30)).days), kind, concept, amount
                )
                seen.add(fingerprint)
            expected_trace[(source, n)] = (ident, state)

    require(cases == {("Ventas", 5): "copia exacta", ("Ventas", 7): "fecha inválida",
                      ("Gastos", 5): "importe inválido"}, "no coinciden los tres casos de borde")
    actual_trace = {}
    reasons = {"Incluido": "Incluido una vez", "Duplicado": "Copia exacta excluida",
               "Revisar": "Fecha o importe inválido"}
    for n, row in tabs["Trazabilidad"].items():
        if n == 1:
            continue
        key = row["A"], int(row["B"])
        require(key not in actual_trace, f"Trazabilidad repite {key}")
        require(reasons.get(row["D"]) == row["E"], f"Trazabilidad: motivo incorrecto en fila {n}")
        actual_trace[key] = row["C"], row["D"]
    require(actual_trace == expected_trace, "Trazabilidad no coincide con las filas de origen")

    amounts = Counter()
    actual_movement = {}
    for n, row in tabs["Movimientos"].items():
        if n == 1:
            continue
        ident, day, kind, concept = (row[c] for c in "ABCD")
        require(ident not in actual_movement, f"Movimientos repite {ident}")
        amount = Decimal(row["E"])
        actual_movement[ident] = day, kind, concept, amount
        amounts[kind] += amount
    require(actual_movement == expected_movement, "Movimientos no coincide con el origen válido")

    states = Counter(state for _, state in actual_trace.values())
    income, expenses = amounts["Ingreso"], amounts["Gasto"]
    balance = income - expenses
    require((income, expenses, balance) == (618000, 259000, 359000),
            "los importes no corresponden a esta demo")
    counts = (sum(sources.values()), states["Incluido"], states["Duplicado"], states["Revisar"])
    require(counts == (10, 7, 1, 2), "los conteos no corresponden a esta demo")
    for n, expected in enumerate((income, expenses, balance, *counts, "OK"), 4):
        cached = tabs["Resumen"][n]["B"]
        actual = cached if isinstance(expected, str) else Decimal(cached)
        require(actual == expected, f"Resumen B{n}: valor guardado no coincide")
    return sources, states, income, expenses, balance, cases


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("libro", nargs="?", type=Path,
                        default=Path(__file__).resolve().parent / "ejemplo-cierre.xlsx")
    args = parser.parse_args()
    try:
        sources, states, income, expenses, balance, cases = audit(args.libro)
    except (OSError, BadZipFile, ET.ParseError, KeyError, IndexError, TypeError,
            ValueError, InvalidOperation) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    print("OK: cinco hojas verificadas")
    print("Origen: " + " | ".join(f"{name}: {count}" for name, count in sources.items()))
    print("Trazabilidad: " + " | ".join(
        f"{name}: {states[name]}" for name in ("Incluido", "Duplicado", "Revisar")
    ))
    print(f"COP: ingresos {income:.0f} | egresos {expenses:.0f} | saldo {balance:.0f}")
    for (source, row), reason in cases.items():
        print(f"Origen {source}, fila {row}: {reason}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
