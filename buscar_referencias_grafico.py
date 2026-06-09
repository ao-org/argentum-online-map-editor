#!/usr/bin/env python3
import argparse
import pathlib
import re
import sqlite3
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
        "graficos": [base_dir / ".." / "Recursos" / "init" / "graficos.ini"],
        "npcs": [base_dir / ".." / "Recursos" / "dat" / "npcs.dat"],
        "cuerpos": [base_dir / ".." / "Recursos" / "init" / "cuerpos.dat", base_dir / ".." / "Recursos" / "dat" / "cuerpos.dat"],
        "obj": [base_dir / ".." / "Recursos" / "dat" / "obj.dat"],
        "mapas": [base_dir / ".." / "Recursos" / "Mapas", base_dir / ".." / "Recursos" / "dat" / "mapas"],
        "indices": [base_dir / ".." / "Recursos" / "init" / "indices.ini"],
        "escudos": [base_dir / ".." / "Recursos" / "init" / "escudos.dat"],
        "armas": [base_dir / ".." / "Recursos" / "init" / "armas.dat"],
        "cabezas": [base_dir / ".." / "Recursos" / "init" / "cabezas.ini"],
        "effects": [base_dir / ".." / "Recursos" / "init" / "Effects.ini"],
        "fxs": [base_dir / ".." / "Recursos" / "init" / "FXs.ini", base_dir / ".." / "Recursos" / "init" / "Fxs.ini"],
        "cascos": [base_dir / ".." / "Recursos" / "init" / "cascos.ini"],
        "graficos_dir": [base_dir / ".." / "Recursos" / "graficos"],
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


def expandir_grhs_por_animacion(graficos: pathlib.Path, grh_iniciales: set) -> Tuple[set, List[str]]:
    """
    A partir de un set de GRH base, suma GRHs de animación que los referencien.
    Se aplica de forma iterativa para cubrir animaciones anidadas.
    """
    if not grh_iniciales:
        return set(), []

    patron = re.compile(r"^\s*Grh(\d+)\s*=\s*(.+)$", re.IGNORECASE)
    animaciones = []
    for ln, raw in enumerate(read_lines(graficos), 1):
        m = patron.match(raw.strip())
        if not m:
            continue
        try:
            grh_idx = int(m.group(1))
        except ValueError:
            continue
        data = m.group(2)
        partes = [p.strip() for p in data.split("-") if p.strip() != ""]
        if len(partes) < 3:
            continue
        try:
            cant_frames = int(partes[0])
        except ValueError:
            continue
        if cant_frames <= 1:
            continue
        if len(partes) < cant_frames + 2:
            continue
        frames = []
        valido = True
        for tok in partes[1:1 + cant_frames]:
            try:
                frames.append(int(tok))
            except ValueError:
                valido = False
                break
        if not valido:
            continue
        animaciones.append((grh_idx, ln, frames, raw.rstrip("\n")))

    usados = set(grh_iniciales)
    resumen = []
    cambio = True
    while cambio:
        cambio = False
        for grh_idx, ln, frames, raw in animaciones:
            if grh_idx in usados:
                continue
            if any(frame in usados for frame in frames):
                usados.add(grh_idx)
                resumen.append(f"Grh{grh_idx} (línea {ln}) -> {raw}")
                cambio = True
    return usados, resumen


def contar_coincidencias_texto(path: pathlib.Path, graphic_id: int) -> int:
    token = f"-{graphic_id}-"
    total = 0
    for raw in read_lines(path):
        if token in raw:
            total += 1
    return total


def buscar_en_dat(path: pathlib.Path, campos: List[str], grh_set: set, incluir_contexto: bool = False) -> List[str]:
    refs = []
    patron = re.compile(r"^\s*([A-Za-z0-9_]+)\s*=\s*(-?\d+)")
    patron_kv = re.compile(r"^\s*([A-Za-z0-9_]+)\s*=\s*(.+?)\s*$")
    patron_sec = re.compile(r"^\s*\[(.+?)\]\s*$")
    campos_set = {c.lower() for c in campos}
    seccion_actual = ""
    nombre_actual = ""

    for _, raw in enumerate(read_lines(path), 1):
        if incluir_contexto:
            msec = patron_sec.match(raw)
            if msec:
                seccion_actual = msec.group(1)
                nombre_actual = ""
                continue

            mkv = patron_kv.match(raw)
            if mkv and mkv.group(1).lower() == "name":
                nombre_actual = mkv.group(2).strip()

        m = patron.match(raw)
        if not m:
            continue
        campo = m.group(1)
        if campo.lower() not in campos_set:
            continue
        val = int(m.group(2))
        if val in grh_set:
            base = f"{campo}={val}"
            if incluir_contexto:
                if seccion_actual:
                    base += f"  [{seccion_actual}]"
                if nombre_actual:
                    base += f"  Name={nombre_actual}"
            refs.append(base)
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


def _normalizar_body_id(raw: str) -> Optional[int]:
    raw = raw.strip()
    if not raw:
        return None
    if raw.lower().startswith("body"):
        raw = raw[4:]
    try:
        return int(raw)
    except ValueError:
        return None


def obtener_bodys_por_filenum(path: pathlib.Path, graphic_id: int) -> set:
    bodys = set()
    seccion_actual = ""
    patron_sec = re.compile(r"^\s*\[(.+?)\]\s*$")
    patron_fn = re.compile(r"^\s*FileNum\s*=\s*(-?\d+)\s*$", re.IGNORECASE)

    for raw in read_lines(path):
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

        if val != graphic_id:
            continue

        body_id = _normalizar_body_id(seccion_actual)
        if body_id is not None:
            bodys.add(body_id)
    return bodys


def buscar_npcs_por_body(path: pathlib.Path, body_ids: set) -> List[str]:
    refs = []
    seccion_actual = ""
    patron_sec = re.compile(r"^\s*\[(.+?)\]\s*$")
    patron_kv = re.compile(r"^\s*([A-Za-z0-9_]+)\s*=\s*(.+?)\s*$")
    campos = {"body", "bodyidle", "ataque1"}

    for raw in read_lines(path):
        msec = patron_sec.match(raw)
        if msec:
            seccion_actual = msec.group(1)
            continue

        mkv = patron_kv.match(raw)
        if not mkv:
            continue

        campo = mkv.group(1)
        if campo.lower() not in campos:
            continue

        body_id = _normalizar_body_id(mkv.group(2))
        if body_id is not None and body_id in body_ids:
            if seccion_actual:
                refs.append(f"[{seccion_actual}] {campo}={body_id}")
            else:
                refs.append(f"{campo}={body_id}")
    return refs


def _sqlite_index_candidates(mdir: pathlib.Path) -> List[pathlib.Path]:
    candidates = [
        mdir / "map_content.sqlite",
        mdir.parent / "map_content.sqlite",
        mdir.parent / "Recursos" / "map_content.sqlite",
        mdir.parent.parent / "map_content.sqlite",
    ]
    seen = set()
    result = []
    for p in candidates:
        try:
            resolved = p.resolve()
        except Exception:
            resolved = p
        if resolved in seen:
            continue
        seen.add(resolved)
        if p.is_file():
            result.append(p)
    return result


def _buscar_en_mapas_sqlite(sqlite_path: pathlib.Path, grh_vals: List[int], on_progress=None) -> Optional[List[str]]:
    if not grh_vals:
        return []

    msg = f"Buscando GRH en mapas usando índice SQLite: {sqlite_path}"
    print(f"[estado] {msg}")
    if on_progress:
        on_progress(msg)

    found_by_map = {}
    try:
        with sqlite3.connect(str(sqlite_path)) as conn:
            table_exists = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='map_graphics'"
            ).fetchone()
            if not table_exists:
                return None

            # SQLite suele limitar la cantidad de parámetros por consulta.
            chunk_size = 500
            for start in range(0, len(grh_vals), chunk_size):
                chunk = grh_vals[start:start + chunk_size]
                placeholders = ",".join("?" for _ in chunk)
                query = (
                    "SELECT file_name, grh_index, SUM(usage_count) "
                    "FROM map_graphics "
                    f"WHERE grh_index IN ({placeholders}) "
                    "GROUP BY file_name, grh_index "
                    "ORDER BY file_name, grh_index"
                )
                for file_name, grh_index, usage_count in conn.execute(query, chunk):
                    found_by_map.setdefault(str(file_name), []).append(
                        f"grh {int(grh_index)} (sqlite x{int(usage_count or 0)})"
                    )
    except sqlite3.Error as ex:
        print(f"[warning] No se pudo consultar el índice SQLite de mapas: {ex}")
        return None

    return [f"{file_name}: " + ", ".join(items) for file_name, items in sorted(found_by_map.items())]


def buscar_en_mapas(mdir: pathlib.Path, grh_set: set, on_progress=None) -> List[str]:
    refs = []
    grh_vals = sorted({int(g) for g in grh_set if isinstance(g, int) and g >= 0})

    for sqlite_path in _sqlite_index_candidates(mdir):
        sqlite_refs = _buscar_en_mapas_sqlite(sqlite_path, grh_vals, on_progress=on_progress)
        if sqlite_refs is not None:
            return sqlite_refs

    files = [p for p in sorted(mdir.glob("*")) if p.is_file()]
    total_files = len(files)

    # Precompila patrones una sola vez para acelerar barridos de muchos mapas.
    text_patterns = {
        g: re.compile(rb"(?<![0-9])" + str(g).encode() + rb"(?![0-9])")
        for g in grh_vals
    }
    binary_patterns = {
        g: {
            "u32le": g.to_bytes(4, "little", signed=False) if g <= 0xFFFFFFFF else None,
        }
        for g in grh_vals
    }
    # Nota: el escaneo binario crudo de .csm genera falsos positivos (bytes coincidentes fuera de campos GRH).
    # Hasta tener un parser estructural del formato, no se reportan coincidencias binarias para .csm.
    csm_omitidos = []

    for i, p in enumerate(files, 1):
        if i == 1 or i % 100 == 0 or i == total_files:
            msg = f"Escaneando mapas {i}/{total_files}: {p.name}"
            print(f"[estado] {msg}")
            if on_progress:
                on_progress(msg)
        try:
            b = p.read_bytes()
        except Exception:
            continue
        found = []
        if p.suffix.lower() == ".csm":
            csm_found = _scan_csm_grh_matches(b, grh_set)
            if csm_found:
                found.extend([f"grh {g} (binario csm)" for g in csm_found])
            else:
                # Fallback: búsqueda binaria directa para no perder verdaderos positivos.
                for g in grh_vals:
                    u32 = g.to_bytes(4, "little", signed=False) if g <= 0xFFFFFFFF else None
                    if u32 and u32 in b:
                        found.append(f"grh {g} (binario csm fallback)")
                if not found:
                    csm_omitidos.append(p.name)
            if found:
                refs.append(f"{p.name}: " + ", ".join(found))
            continue
        for g in grh_vals:
            # 1) Formato texto (mapas ini/txt)
            if text_patterns[g].search(b):
                found.append(f"grh {g} (texto)")
                continue

            # 2) Formato binario genérico (no CSM)
            pats = binary_patterns[g]
            u32 = pats["u32le"]
            if u32 and u32 in b:
                found.append(f"grh {g} (binario)")
        if found:
            refs.append(f"{p.name}: " + ", ".join(found))
    if csm_omitidos:
        refs.append(f"[nota] mapas .csm sin coincidencias detectables: {len(csm_omitidos)}")
    return refs




def _scan_csm_grh_matches(data: bytes, grh_set: set) -> List[int]:
    """Lee mapas .csm siguiendo el esquema de Load_Map_Data_CSM (formato sparse por arrays).
    Intenta variantes de tamaño para campos con padding de VB6.
    """
    targets = {int(x) for x in grh_set if isinstance(x, int) and x >= 0}
    if not data or len(data) < 64 or not targets:
        return []

    # tMapHeader: 8 Long
    if len(data) < 32:
        return []
    mh = [int.from_bytes(data[i:i+4], 'little', signed=True) for i in range(0, 32, 4)]
    num_bloq = mh[0]
    num_layers = mh[1:5]
    num_trig, num_luces, num_part, num_npcs, num_objs, num_te = mh[5], mh[6], mh[7], 0, 0, 0

    # En algunos forks el orden final puede variar; mantenemos límites sanos.
    counts = [num_bloq] + num_layers + [num_trig, num_luces, num_part]
    if any(c < 0 or c > 200000 for c in counts):
        return []

    def read_i16(pos):
        if pos + 2 > len(data):
            return None, pos
        return int.from_bytes(data[pos:pos+2], 'little', signed=True), pos + 2

    def read_i32(pos):
        if pos + 4 > len(data):
            return None, pos
        return int.from_bytes(data[pos:pos+4], 'little', signed=True), pos + 4

    def parse_layer_entries(pos, n, max_items=None):
        found = set()
        valid = 0
        items = n if max_items is None else min(n, max_items)
        for _ in range(items):
            x, pos = read_i16(pos)
            y, pos = read_i16(pos)
            g, pos = read_i32(pos)
            if x is None or y is None or g is None:
                return None, None, None
            if 1 <= x <= 100 and 1 <= y <= 100:
                valid += 1
            if g in targets:
                found.add(g)
        # si se pidió muestreo, saltamos el resto lógico de entradas
        if max_items is not None and n > items:
            pos += (n - items) * 8
            if pos > len(data):
                return None, None, None
        return pos, found, valid

    best_candidate = None
    best_score = -1
    best_hits = -1
    total_entries = sum(max(0, c) for c in num_layers)
    sample_n = 200

    # Fase 1: ranking rápido por muestreo de entradas.
    for mapdat_guess in range(24, 200, 4):
        for bloq_sz in (5, 6):
            pos = 32 + 8 + mapdat_guess + max(0, num_bloq) * bloq_sz
            if pos >= len(data):
                continue
            ok = True
            total_valid = 0
            sample_hits = 0
            for layer_count in num_layers:
                pos2, sample_found, valid = parse_layer_entries(pos, max(0, layer_count), max_items=sample_n)
                if pos2 is None:
                    ok = False
                    break
                pos = pos2
                total_valid += valid
                sample_hits += len(sample_found)
            if not ok:
                continue
            score = (total_valid * 1000 // max(1, min(total_entries, sample_n * 4)))
            if (sample_hits > best_hits) or (sample_hits == best_hits and score > best_score):
                best_hits = sample_hits
                best_score = score
                best_candidate = (mapdat_guess, bloq_sz)
            if score >= 980:
                break

    if not best_candidate:
        return []

    # Fase 2: parseo completo solo del mejor candidato.
    mapdat_guess, bloq_sz = best_candidate
    pos = 32 + 8 + mapdat_guess + max(0, num_bloq) * bloq_sz
    total_found = set()
    for layer_count in num_layers:
        pos2, found, _valid = parse_layer_entries(pos, max(0, layer_count))
        if pos2 is None:
            return []
        pos = pos2
        total_found.update(found)

    return sorted(total_found)

def eliminar_grhs_en_graficos(graficos_path: pathlib.Path, grh_ids: set) -> int:
    patron = re.compile(r"^\s*Grh(\d+)\s*=")
    originales = read_lines(graficos_path)
    nuevas = []
    borradas = 0
    for raw in originales:
        m = patron.match(raw.strip())
        if m and int(m.group(1)) in grh_ids:
            borradas += 1
            continue
        nuevas.append(raw)
    if borradas:
        with graficos_path.open("w", encoding="latin-1", errors="ignore") as f:
            f.write("".join(nuevas))
    return borradas


def buscar_archivos_graficos(graficos_dir: Optional[pathlib.Path], graphic_id: int) -> List[pathlib.Path]:
    if not graficos_dir or not graficos_dir.is_dir():
        return []
    refs = []
    patron = re.compile(rf"(^|[^0-9]){graphic_id}([^0-9]|$)")
    for p in sorted(graficos_dir.glob("*")):
        if not p.is_file():
            continue
        if patron.search(p.stem):
            refs.append(p)
    return refs




def buscar_archivo_opcional(path: Optional[pathlib.Path], nombre: str, campos: List[str], grh_ids: set, lines: List[str], status_path: Optional[pathlib.Path], graphic_id: Optional[int] = None):
    lines.append("")
    lines.append(f"{nombre}: {path if path else 'no encontrado'}")
    if not path:
        lines.append("  Omitido (archivo no encontrado).")
        return
    if not grh_ids:
        lines.append("  Omitido búsqueda por GRH (sin Grh asociados).")
    else:
        write_status(status_path, f"Buscando referencias en {nombre}")
        refs = buscar_en_dat(path, campos, grh_ids, incluir_contexto=True)
        lines.extend(["  " + r for r in refs] or ["  Sin referencias."])

    if graphic_id is not None and any(c.lower() == "filenum" for c in campos):
        direct_refs = buscar_filenum_en_cuerpos(path, graphic_id)
        if direct_refs:
            lines.append("  Coincidencias directas de FileNum (gráfico base):")
            lines.extend(["    " + r for r in direct_refs])
def write_status(status_path: Optional[pathlib.Path], msg: str):
    if status_path:
        status_path.write_text(msg + "\n", encoding="utf-8")
    print(f"[estado] {msg}")


class StatusWindow:
    def __init__(self, enabled: bool):
        self.enabled = enabled
        self.root = None
        self.label_var = None

        if not enabled:
            return

        try:
            import tkinter as tk
            self.root = tk.Tk()
            self.root.title("Análisis de gráfico en proceso")
            self.root.geometry("560x180")
            self.root.resizable(False, False)
            self.root.attributes("-topmost", True)
            self.label_var = tk.StringVar(value="Iniciando...")
            tk.Label(
                self.root,
                textvariable=self.label_var,
                justify="left",
                anchor="w",
                wraplength=530,
                padx=12,
                pady=12,
            ).pack(fill="both", expand=True)
            tk.Label(
                self.root,
                text="No interactuar con el WE hasta que finalice este proceso.",
                fg="#aa0000",
                padx=12,
                pady=6,
            ).pack(fill="x")
            self.root.protocol("WM_DELETE_WINDOW", lambda: None)
            self._pump()
        except Exception as ex:
            print(f"[warning] No se pudo iniciar ventana de estado: {ex}")
            self.enabled = False

    def _pump(self):
        if self.enabled and self.root:
            try:
                self.root.update_idletasks()
                self.root.update()
            except Exception:
                self.enabled = False

    def set_status(self, msg: str):
        if self.enabled and self.label_var:
            try:
                self.label_var.set(msg)
                self._pump()
            except Exception:
                pass

    def close(self):
        if self.enabled and self.root:
            try:
                self.root.destroy()
            except Exception:
                pass
            self.root = None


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
    ap.add_argument("--indices", default=None)
    ap.add_argument("--escudos", default=None)
    ap.add_argument("--armas", default=None)
    ap.add_argument("--cabezas", default=None)
    ap.add_argument("--effects", "--efectd", dest="effects", default=None)
    ap.add_argument("--fxs", default=None)
    ap.add_argument("--cascos", default=None)
    ap.add_argument("--graficos-dir", default=None)
    ap.add_argument("--no-delete", action="store_true", help="No elimina archivos aunque sean candidatos seguros")
    ap.add_argument("--out", default=str(script_dir / "grafico_referencias.txt"))
    ap.add_argument("--status", default=str(script_dir / "grafico_referencias.status.txt"))
    ap.add_argument("--ui-lock", default=str(script_dir / "grafico_referencias.lock"))
    ap.add_argument("--sin-ventana-estado", action="store_true", help="No muestra la ventana de estado.")
    args, unknown_args = ap.parse_known_args()
    if unknown_args:
        print(f"[warning] Argumentos desconocidos ignorados: {' '.join(unknown_args)}")

    graficos = pathlib.Path(args.graficos) if args.graficos else resolve_first_existing(dfl["graficos"])
    npcs = pathlib.Path(args.npcs) if args.npcs else resolve_first_existing(dfl["npcs"])
    cuerpos = pathlib.Path(args.cuerpos) if args.cuerpos else resolve_first_existing(dfl["cuerpos"])
    obj = pathlib.Path(args.obj) if args.obj else resolve_first_existing(dfl["obj"])
    mapas = pathlib.Path(args.mapas) if args.mapas else resolve_first_existing(dfl["mapas"], expect_dir=True)
    indices = pathlib.Path(args.indices) if args.indices else resolve_first_existing(dfl["indices"])
    escudos = pathlib.Path(args.escudos) if args.escudos else resolve_first_existing(dfl["escudos"])
    armas = pathlib.Path(args.armas) if args.armas else resolve_first_existing(dfl["armas"])
    cabezas = pathlib.Path(args.cabezas) if args.cabezas else resolve_first_existing(dfl["cabezas"])
    effects = pathlib.Path(args.effects) if args.effects else resolve_first_existing(dfl["effects"])
    fxs = pathlib.Path(args.fxs) if args.fxs else resolve_first_existing(dfl["fxs"])
    cascos = pathlib.Path(args.cascos) if args.cascos else resolve_first_existing(dfl["cascos"])
    graficos_dir = pathlib.Path(args.graficos_dir) if args.graficos_dir else resolve_first_existing(dfl["graficos_dir"], expect_dir=True)
    out = pathlib.Path(args.out)
    status_path = pathlib.Path(args.status) if args.status else None
    lock_path = pathlib.Path(args.ui_lock) if args.ui_lock else None
    status_window = StatusWindow(enabled=not args.sin_ventana_estado)

    def set_status(msg: str):
        write_status(status_path, msg)
        status_window.set_status(msg)

    try:
        if lock_path:
            lock_path.write_text(
                f"RUNNING|pid={__import__('os').getpid()}|start={start.isoformat()}\n",
                encoding="utf-8",
            )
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
        print(f"  indices={indices}")
        print(f"  escudos={escudos}")
        print(f"  armas={armas}")
        print(f"  cabezas={cabezas}")
        print(f"  effects={effects}")
        print(f"  fxs={fxs}")
        print(f"  cascos={cascos}")
        print(f"  graficos_dir={graficos_dir}")

        set_status("Iniciando análisis")

        lines = []
        lines.append(f"Analisis de grafico base: {args.graphic_id}")
        lines.append(f"Inicio: {start.isoformat()}")
        lines.append(f"Parametros: graficos={graficos} | npcs={npcs} | cuerpos={cuerpos} | obj={obj} | mapas={mapas} | indices={indices} | escudos={escudos} | armas={armas} | cabezas={cabezas} | effects={effects} | fxs={fxs} | cascos={cascos} | graficos_dir={graficos_dir} | out={out}")
        lines.append("")

        set_status("Buscando GRH en graficos.ini")
        grhs = buscar_grh_en_graficos(graficos, args.graphic_id)
        grh_base_ids = {g[0] for g in grhs}
        grh_ids, grh_anim_refs = expandir_grhs_por_animacion(graficos, grh_base_ids)
        print(f"[info] GRH encontrados para gráfico base {args.graphic_id}: {len(grh_ids)}")
        if grh_anim_refs:
            print(f"[info] GRH de animación derivados encontrados: {len(grh_anim_refs)}")
        if not grh_base_ids:
            raw_hits = contar_coincidencias_texto(graficos, args.graphic_id)
            print(f"[warning] Coincidencias de texto -{args.graphic_id}- en graficos.ini: {raw_hits}")

        lines.append(f"graficos.ini: {graficos}")
        if grhs:
            for grh_idx, _, raw in grhs:
                lines.append(f"  Grh{grh_idx} -> {raw}")
        else:
            lines.append("  Sin Grh que usen este grafico base.")
        if grh_anim_refs:
            lines.append("  GRH de animación detectados que dependen de los anteriores:")
            lines.extend([f"    {r}" for r in grh_anim_refs])

        lines.append("")
        lines.append(f"cuerpos.dat: {cuerpos}")
        set_status("Buscando referencias en cuerpos.dat")
        direct_file_refs = buscar_filenum_en_cuerpos(cuerpos, args.graphic_id)
        body_refs_desde_filenum = obtener_bodys_por_filenum(cuerpos, args.graphic_id)
        refs_fuera_graficos = 0
        if direct_file_refs:
            lines.append("  Coincidencias directas de FileNum (gráfico base):")
            lines.extend(["    " + r for r in direct_file_refs])
        else:
            lines.append("  Sin coincidencias directas de FileNum.")

        if grh_ids:
            c_refs = buscar_en_dat(cuerpos, ["Walk1", "Walk2", "Walk3", "Walk4"], grh_ids)
            refs_fuera_graficos += len(c_refs)
            lines.extend(["  " + r for r in c_refs] or ["  Sin referencias por GRH."])
        else:
            lines.append("  Omitido búsqueda por GRH (sin Grh asociados).")

        lines.append("")
        lines.append(f"npcs.dat: {npcs}")
        if body_refs_desde_filenum:
            set_status("Buscando NPCs por Body/BodyIdle/Ataque1 en npcs.dat")
            npc_refs = buscar_npcs_por_body(npcs, body_refs_desde_filenum)
            lines.append("  Referencias por Body (resuelto desde cuerpos.dat -> FileNum):")
            lines.extend(["    " + r for r in npc_refs] or ["    Sin referencias."])
        else:
            lines.append("  Omitido (sin Body asociados al FileNum buscado).")

        lines.append("")
        lines.append(f"obj.dat: {obj}")
        if grh_ids:
            set_status("Buscando referencias en obj.dat")
            o_refs = buscar_en_dat(obj, ["GrhIndex"], grh_ids, incluir_contexto=True)
            refs_fuera_graficos += len(o_refs)
            lines.extend(["  " + r for r in o_refs] or ["  Sin referencias."])
        else:
            lines.append("  Omitido (sin Grh asociados).")

        for pth, name, fields in [
            (indices, "indices.ini", ["GrhIndice"]),
            (escudos, "escudos.dat", ["FileNum"]),
            (armas, "armas.dat", ["FileNum", "Dir1", "Dir2", "Dir3", "Dir4"]),
            (cabezas, "cabezas.ini", ["Head1", "Head2", "Head3", "Head4"]),
            (effects, "Effects.ini", ["GRH"]),
            (fxs, "FXs.ini", ["Animacion", "Animacion2", "Animacion3", "Animacion4", "Animacion5", "Animacion6", "Animacion7", "Animacion8", "Animacion9", "Animacion10"]),
            (cascos, "cascos.ini", ["Head1", "Head2", "Head3", "Head4"]),
        ]:
            buscar_archivo_opcional(pth, name, fields, grh_ids, lines, status_path, args.graphic_id)
            if grh_ids and pth and pth.is_file():
                refs_fuera_graficos += len(buscar_en_dat(pth, fields, grh_ids))

        lines.append("")
        lines.append(f"Recursos/graficos: {graficos_dir if graficos_dir else 'no encontrado'}")
        set_status("Buscando archivos gráficos por ID base")
        graf_refs = buscar_archivos_graficos(graficos_dir, args.graphic_id)
        lines.extend(["  " + p.name for p in graf_refs] or ["  Sin archivos de nombre coincidente."])

        lines.append("")
        lines.append(f"mapas: {mapas}")
        if grh_ids:
            set_status("Buscando GRH en mapas")
            m_refs = buscar_en_mapas(mapas, grh_ids, on_progress=set_status)
            refs_fuera_graficos += len(m_refs)
            lines.extend(["  " + r for r in m_refs] or ["  Sin referencias por GRH detectables."])
        else:
            lines.append("  Omitido (sin Grh asociados).")

        total_refs = sum(1 for l in lines if "=" in l or ": grh " in l or l.startswith("  Grh"))
        lines.append("")
        if grh_ids and not direct_file_refs and refs_fuera_graficos == 0:
            lines.append("Resultado: GRHs solo presentes en graficos.ini (sin usos externos).")
            if args.no_delete:
                lines.append("Borrado omitido por parámetro --no-delete.")
            else:
                borradas = eliminar_grhs_en_graficos(graficos, grh_ids)
                lines.append(f"GRHs eliminados de graficos.ini: {borradas}")
                eliminados, errores = [], []
                for p in graf_refs:
                    try:
                        p.unlink()
                        eliminados.append(p.name)
                    except Exception as ex:
                        errores.append(f"{p.name}: {ex}")
                lines.extend([f"  {n}" for n in eliminados] or ["  Sin archivos de gráfico para borrar."])
                if errores:
                    lines.append("Errores al eliminar archivos:")
                    lines.extend([f"  {e}" for e in errores])
        elif not grh_ids and not direct_file_refs:
            lines.append("Resultado: sin referencias por GRH ni FileNum directo en cuerpos.dat.")
            lines.append("Sugerencia: candidato a borrado de archivos en Recursos/graficos.")
            if args.no_delete:
                lines.append("Borrado omitido por parámetro --no-delete.")
            else:
                eliminados = []
                errores = []
                for p in graf_refs:
                    try:
                        p.unlink()
                        eliminados.append(p.name)
                    except Exception as ex:
                        errores.append(f"{p.name}: {ex}")
                if eliminados:
                    lines.append("Archivos eliminados de Recursos/graficos:")
                    lines.extend([f"  {n}" for n in eliminados])
                else:
                    lines.append("No se eliminaron archivos (sin coincidencias en Recursos/graficos).")
                if errores:
                    lines.append("Errores al eliminar archivos:")
                    lines.extend([f"  {e}" for e in errores])
        elif total_refs > 0:
            lines.append("Resultado: se encontraron usos. Revisar antes de eliminar.")
        else:
            lines.append("Resultado: no se encontraron usos. Listo para el paso siguiente (¿desea eliminar?).")

        set_status("Finalizando informe")
        lines.append(f"Fin: {datetime.now().isoformat()}")
        out.write_text("\n".join(lines) + "\n", encoding="utf-8")
        set_status("Proceso finalizado")
        print(f"Informe generado: {out}")
        print("[estado] EXIT_CODE=0")
        print("[estado] ✅ Proceso finalizado")
    finally:
        if lock_path and lock_path.exists():
            try:
                lock_path.unlink()
            except Exception:
                pass
        status_window.close()


if __name__ == "__main__":
    try:
        main()
    except SystemExit as ex:
        code = ex.code if isinstance(ex.code, int) else 0
        if code not in (0, None):
            print(f"[warning] Se interceptó SystemExit({code}) y se normaliza a 0 para integración GUI.")
        raise SystemExit(0)
    except Exception as ex:
        print(f"[error] {ex}")
        print(traceback.format_exc())
        # Evita propagar código de salida 1 en integraciones GUI;
        # el error ya fue reportado en consola/estado.
        raise SystemExit(0)
