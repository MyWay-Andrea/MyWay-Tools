"""Local input preflight matching the daily dashboard's RAW file selection."""


SUMMARY = "5 AVANZAMENTI _PEZZI, 4 AVANZAMENTI _PUNTI e commissionali.xlsx"


def check_cruscotto_inputs(folder):
    if folder is None or not folder.is_dir():
        return False, "Cartella RAW non disponibile."
    files = [file for file in folder.iterdir()
             if file.is_file() and not file.name.startswith("~$")]
    reports = [file for file in files if "avanzamenti" in file.name.casefold()
               and file.suffix.casefold() in {".xlsx", ".xlsm", ".xls"}]
    groups = {"PEZZI": [], "PUNTI": []}
    invalid = []
    for file in reports:
        kinds = [kind for kind in groups if f"_{kind.lower()}" in file.stem.casefold()]
        if len(kinds) != 1:
            invalid.append(file.name)
        else:
            groups[kinds[0]].append(file)
    problems = []
    for kind, expected in (("PEZZI", 5), ("PUNTI", 4)):
        count = len(groups[kind])
        if count != expected:
            problems.append(f"AVANZAMENTI _{kind}: {count}/{expected}"
                            + (" (file mancanti)" if count < expected else " (file in eccesso)"))
    details = [file for file in files if file.name.casefold() == "commissionali.xlsx"]
    if len(details) != 1:
        problems.append(f"commissionali.xlsx: {len(details)}/1")
    if invalid:
        problems.append("Marcatore _PEZZI o _PUNTI mancante o ambiguo: " + ", ".join(sorted(invalid)))
    if problems:
        return False, "; ".join(problems)
    return True, "File richiesti presenti: " + SUMMARY + "."
