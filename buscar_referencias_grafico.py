#!/usr/bin/env python3
import argparse
import pathlib
import re
import traceback
from datetime import datetime
from typing import List, Tuple, Optional


def read_lines(path: pathlib.Path):
    for enc in ("utf-8", "latin-1", "cp1252"):
        try:
            with path.open("r", encoding=enc, errors="strict") as f:
                return f.readlines()
        except Exception:
            pass
    with path.open("r", encoding="latin-1", errors="ignore") as f:
        return f.readlines()


def resolve_first_existing(paths: List[pathlib.Path], expect_dir: bool = False) -> Optional[pathlib.Path]:
    for p in paths:
        if expect_dir and p.is_dir():
            return p
        if not expect_dir and p.is_file():
            return p
    return None


def default_paths(base_dir: pathlib.Path):
    return {
        "graficos": [base_dir / ".." / "Recurso" / "init" / "graficos.ini", base_dir / ".." / "Recursos" / "init" / "graficos.ini"],
        "npcs": [base_dir / ".." / "Recurso" / "dat" / "npcs.dat", base_dir / ".." / "Recursos" / "dat" / "npcs.dat"],
        "cuerpos": [
            base_dir / ".." / "Recurso" / "init" / "cuerpos.dat",
            base_dir / ".." / "Recursos" / "init" / "cuerpos.dat",
            base_dir / ".." / "Recurso" / "dat" / "cuerpos.dat",
            base_dir / ".." / "Recursos" / "dat" / "cuerpos.dat",
        ],
        "obj": [base_dir / ".." / "Recurso" / "dat" / "obj.dat", base_dir / ".." / "Recursos" / "dat" / "obj.dat"],
        "mapas": [
            base_dir / ".." / "Recurso" / "Mapas",
            base_dir / ".." / "Recursos" / "Mapas",
            base_dir / ".." / "Recurso" / "dat" / "mapas",
            base_dir / ".." / "Recursos" / "dat" / "mapas",
        ],
    }


def buscar_grh_en_graficos(graficos: pathlib.Path, graphic_id: int) -> List[Tuple[int, int, str]]:
    hallados = []
    patron = re.compile(r"^\s*Grh(\d+)\s*=\s*(.+)$", re.IGNORECASE)
    for ln, raw in enumerate(read_lines(graficos), 1):
        m = patron.match(raw.strip())
        if not m:
            continue
        grh_idx = int(m.group(1))
        data = m.group(2)
        partes = data.split("-")
        if len(partes) >= 2 and partes[0].strip() == "1":
            try:
                base = int(partes[1])
            except ValueError:
                continue
            if base == graphic_id:
                hallados.append((grh_idx, ln, raw.rstrip("\n")))
    return hallados


def contar_coincidencias_texto(path: pathlib.Path, graphic_id: int) -> int:
    token = f"-{graphic_id}-"
    total = 0
    for raw in read_lines(path):
        if token in raw:
            total += 1
    return total


def buscar_en_dat(path: pathlib.Path, campos: List[str], grh_set: set) -> List[str]:
    refs = []
    patron = re.compile(r"^\s*([A-Za-z0-9_]+)\s*=\s*(-?\d+)")
    campos_set = {c.lower() for c in campos}
    for _, raw in enumerate(read_lines(path), 1):
        m = patron.match(raw)
        if not m:
            continue
        campo = m.group(1)
        if campo.lower() not in campos_set:
            continue
        val = int(m.group(2))
        if val in grh_set:
            refs.append(f"{campo}={val}")
    return refs


def buscar_filenum_en_cuerpos(path: pathlib.Path, graphic_id: int) -> List[str]:
    refs = []
    seccion_actual = ""
    patron_sec = re.compile(r"^\s*\[(.+?)\]\s*$")
    patron_fn = re.compile(r"^\s*FileNum\s*=\s*(-?\d+)\s*$", re.IGNORECASE)

    for ln, raw in enumerate(read_lines(path), 1):
        msec = patron_sec.match(raw)
        if msec:
            seccion_actual = msec.group(1)
            continue

        mfn = patron_fn.match(raw)
        if not mfn:
            continue

        try:
            val = int(mfn.group(1))
        except ValueError:
            continue

        if val == graphic_id:
            if seccion_actual:
                refs.append(f"[{seccion_actual}] FileNum={val}")
            else:
                refs.append(f"FileNum={val}")

    return refs


def buscar_en_mapas(mdir: pathlib.Path, grh_set: set) -> List[str]:
    refs = []
    files = [p for p in sorted(mdir.glob("*")) if p.is_file()]
    total_files = len(files)
    for i, p in enumerate(files, 1):
        if i == 1 or i % 100 == 0 or i == total_files:
            print(f"[estado] Escaneando mapas {i}/{total_files}: {p.name}")
        try:
            b = p.read_bytes()
        except Exception:
            continue
        found = []
        for g in grh_set:
            if re.search(rb"\b" + str(g).encode() + rb"\b", b):
                found.append(f"grh {g} (texto)")
                continue
            if g <= 65535 and g.to_bytes(2, "little") in b:
                found.append(f"grh {g} (bin16)")
                continue
            if g.to_bytes(4, "little") in b:
                found.append(f"grh {g} (bin32)")
        if found:
            refs.append(f"{p.name}: " + ", ".join(found))
    return refs


def write_status(status_path: Optional[pathlib.Path], msg: str):
    if status_path:
        status_path.write_text(msg + "\n", encoding="utf-8")
    print(f"[estado] {msg}")


def main():
    start = datetime.now()
    script_dir = pathlib.Path(__file__).resolve().parent
    dfl = default_paths(script_dir)

    ap = argparse.ArgumentParser(description="Busca referencias de un gráfico base (sin necesidad de VB6).")
    ap.add_argument("graphic_id", type=int, help="ID del gráfico base")
    ap.add_argument("--graficos", default=None)
    ap.add_argument("--npcs", default=None)
    ap.add_argument("--cuerpos", default=None)
    ap.add_argument("--obj", default=None)
    ap.add_argument("--mapas", default=None)
    ap.add_argument("--out", default=str(script_dir / "grafico_referencias.txt"))
    ap.add_argument("--status", default=str(script_dir / "grafico_referencias.status.txt"))
    args = ap.parse_args()

    graficos = pathlib.Path(args.graficos) if args.graficos else resolve_first_existing(dfl["graficos"])
    npcs = pathlib.Path(args.npcs) if args.npcs else resolve_first_existing(dfl["npcs"])
    cuerpos = pathlib.Path(args.cuerpos) if args.cuerpos else resolve_first_existing(dfl["cuerpos"])
    obj = pathlib.Path(args.obj) if args.obj else resolve_first_existing(dfl["obj"])
    mapas = pathlib.Path(args.mapas) if args.mapas else resolve_first_existing(dfl["mapas"], expect_dir=True)
    out = pathlib.Path(args.out)
    status_path = pathlib.Path(args.status) if args.status else None

    missing = []
    if not graficos:
        missing.append("graficos.ini")
    if not npcs:
        missing.append("npcs.dat")
    if not cuerpos:
        missing.append("cuerpos.dat")
    if not obj:
        missing.append("obj.dat")
    if not mapas:
        missing.append("mapas/")
    if missing:
        raise FileNotFoundError("No se pudieron resolver rutas: " + ", ".join(missing))

    print("[info] Rutas resueltas:")
    print(f"  graficos={graficos}")
    print(f"  npcs={npcs}")
    print(f"  cuerpos={cuerpos}")
    print(f"  obj={obj}")
    print(f"  mapas={mapas}")

    write_status(status_path, "Iniciando análisis")

    lines = []
    lines.append(f"Analisis de grafico base: {args.graphic_id}")
    lines.append(f"Inicio: {start.isoformat()}")
    lines.append(f"Parametros: graficos={graficos} | npcs={npcs} | cuerpos={cuerpos} | obj={obj} | mapas={mapas} | out={out}")
    lines.append("")

    write_status(status_path, "Buscando GRH en graficos.ini")
    grhs = buscar_grh_en_graficos(graficos, args.graphic_id)
    grh_ids = {g[0] for g in grhs}
    print(f"[info] GRH encontrados para gráfico base {args.graphic_id}: {len(grh_ids)}")
    if not grh_ids:
        raw_hits = contar_coincidencias_texto(graficos, args.graphic_id)
        print(f"[warning] Coincidencias de texto -{args.graphic_id}- en graficos.ini: {raw_hits}")

    lines.append(f"graficos.ini: {graficos}")
    if grhs:
        for grh_idx, _, raw in grhs:
            lines.append(f"  Grh{grh_idx} -> {raw}")
    else:
        lines.append("  Sin Grh que usen este grafico base.")

    lines.append("")
    lines.append(f"npcs.dat: {npcs}")
    if grh_ids:
        write_status(status_path, "Buscando referencias en npcs.dat")
        lines.extend(["  " + r for r in buscar_en_dat(npcs, ["Body", "BodyIdle", "Ataque1"], grh_ids)] or ["  Sin referencias."])
    else:
        lines.append("  Omitido (sin Grh asociados).")

    lines.append("")
    lines.append(f"cuerpos.dat: {cuerpos}")
    write_status(status_path, "Buscando referencias en cuerpos.dat")
    direct_file_refs = buscar_filenum_en_cuerpos(cuerpos, args.graphic_id)
    if direct_file_refs:
        lines.append("  Coincidencias directas de FileNum (gráfico base):")
        lines.extend(["    " + r for r in direct_file_refs])
    else:
        lines.append("  Sin coincidencias directas de FileNum.")

    if grh_ids:
        c_refs = buscar_en_dat(cuerpos, ["Walk1", "Walk2", "Walk3", "Walk4"], grh_ids)
        lines.extend(["  " + r for r in c_refs] or ["  Sin referencias por GRH."])
    else:
        lines.append("  Omitido búsqueda por GRH (sin Grh asociados).")

    lines.append("")
    lines.append(f"obj.dat: {obj}")
    if grh_ids:
        write_status(status_path, "Buscando referencias en obj.dat")
        lines.extend(["  " + r for r in buscar_en_dat(obj, ["GrhIndex"], grh_ids)] or ["  Sin referencias."])
    else:
        lines.append("  Omitido (sin Grh asociados).")

    lines.append("")
    lines.append(f"mapas: {mapas}")
    if grh_ids:
        write_status(status_path, "Buscando GRH en mapas")
        m_refs = buscar_en_mapas(mapas, grh_ids)
        lines.extend(["  " + r for r in m_refs] or ["  Sin referencias por GRH detectables."])
    else:
        lines.append("  Omitido (sin Grh asociados).")

    total_refs = sum(1 for l in lines if "=" in l or ": grh " in l or l.startswith("  Grh"))
    lines.append("")
    if total_refs > 0:
        lines.append("Resultado: se encontraron usos. Revisar antes de eliminar.")
    else:
        lines.append("Resultado: no se encontraron usos. Listo para el paso siguiente (¿desea eliminar?).")

    write_status(status_path, "Finalizando informe")
    lines.append(f"Fin: {datetime.now().isoformat()}")
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    write_status(status_path, "Proceso finalizado")
    print(f"Informe generado: {out}")
    print("[estado] ✅ Proceso finalizado")


if __name__ == "__main__":
    try:
        main()
    except Exception as ex:
        print(f"[error] {ex}")
        print(traceback.format_exc())
        raise
