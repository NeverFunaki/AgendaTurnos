"""Crea AgendaTurnos.zip sin .git ni cachés. Uso: python scripts/empaquetar.py"""
import zipfile
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
DESTINO = RAIZ / "AgendaTurnos.zip"
EXCLUIR = {".git", "__pycache__", "node_modules", "informe", ".vscode"}

with zipfile.ZipFile(DESTINO, "w", zipfile.ZIP_DEFLATED) as z:
    for f in sorted(RAIZ.rglob("*")):
        rel = f.relative_to(RAIZ)
        if (f.is_file() and f != DESTINO and not EXCLUIR & set(rel.parts)
                and f.name != ".env" and f.suffix not in (".pyc", ".docx", ".tar")):
            z.write(f, Path("AgendaTurnos") / rel)
print("Creado", DESTINO)
