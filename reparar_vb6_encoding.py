from pathlib import Path

EXTENSIONES = {".frm", ".bas", ".cls", ".ctl", ".pag", ".vbp"}

reemplazos = {
    "Ã¡": "á", "Ã©": "é", "Ã­": "í", "Ã³": "ó", "Ãº": "ú",
    "ÃÁ": "Á", "Ã‰": "É", "ÃÍ": "Í", "Ã“": "Ó", "Ãš": "Ú",
    "Ã±": "ñ", "Ã‘": "Ñ",
    "Â¿": "¿", "Â¡": "¡",
    "Âº": "º", "Âª": "ª",
    "Â°": "°",
    "Ã¼": "ü", "Ãœ": "Ü",
    "â€“": "–",
    "â€”": "—",
    "â€˜": "‘",
    "â€™": "’",
    "â€œ": "“",
    "â€": "”",
    "â€¦": "…",
    "Â ": " ",
}

carpeta = Path(".")
archivos_modificados = []

for archivo in carpeta.rglob("*"):
    if archivo.suffix.lower() not in EXTENSIONES:
        continue

    try:
        texto = archivo.read_text(encoding="latin-1")
    except UnicodeDecodeError:
        print(f"No pude leer: {archivo}")
        continue

    original = texto

    for malo, bueno in reemplazos.items():
        texto = texto.replace(malo, bueno)

    if texto != original:
        backup = archivo.with_suffix(archivo.suffix + ".bak")
        backup.write_text(original, encoding="latin-1")
        archivo.write_text(texto, encoding="latin-1")
        archivos_modificados.append(str(archivo))

print("Archivos modificados:")
for a in archivos_modificados:
    print(" -", a)

print(f"\nTotal: {len(archivos_modificados)} archivo(s).")