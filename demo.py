"""Create a fictional directory tree and export its Excel inventory."""

from pathlib import Path

from extracteur import export


if __name__ == "__main__":
    root = Path("chantier-demo").resolve()
    names = (
        "BAT-DEMO/CFO/DEMO-CFO-EXE-001_REV-01.dwg",
        "BAT-DEMO/CFO/DEMO-CFO-EXE-001_REV-02.dwg",
        "BAT-DEMO/CFA/DEMO-CFA-FT-002_REV-B.dwg",
    )
    for name in names:
        path = root / name
        path.parent.mkdir(parents=True, exist_ok=True)
        try:
            path.touch(exist_ok=False)
        except FileExistsError:
            pass
    print(f"{export(root, Path('SUIVI_DEMO.xlsx').resolve())} documents fictifs recensés.")
