#!/usr/bin/env python3
import argparse
import os
import re
import json
import hashlib
import pathlib
import olefile
from multiprocessing import Pool, cpu_count

TABLES_ROOT = "/home/superhac/tables"
OUTPUT_FILE = "tables-simdb.txt"
NGRAM_SIZE = 4
FEATURE_BINS = 4096
TABLEINFO_PATHS = {
    "table_name_meta": "tableinfo/tablename",
    "manufacturer": "tableinfo/companyname",
    "year": "tableinfo/companyyear",
    "author": "tableinfo/authorname",
    "table_version": "tableinfo/tableversion",
}


def stream_is_gamedata(stream_path):
    lower_parts = [p.lower() for p in stream_path]
    return any(part == "gamedata" for part in lower_parts)


def find_printable_runs(data, min_len=512):
    runs = []
    start = None
    for i, ch in enumerate(data):
        is_printable = (32 <= ch < 127) or ch in (9, 10, 13)
        if is_printable and start is None:
            start = i
        elif (not is_printable) and start is not None:
            if i - start >= min_len:
                runs.append((start, i))
            start = None
    if start is not None and len(data) - start >= min_len:
        runs.append((start, len(data)))
    return runs


def find_code_offset_after(data):
    idx = 0
    while True:
        code_pos = data.find(b"CODE", idx)
        if code_pos == -1:
            return -1

        offset = code_pos + 4
        if offset + 4 <= len(data):
            length = int.from_bytes(data[offset:offset + 4], "little", signed=True)
            if 0 < length <= (len(data) - (offset + 4)):
                vbscript = data[offset + 4:offset + 4 + length]
                if (
                    b"Option Explicit" in vbscript or
                    b"Sub " in vbscript or
                    b"Function " in vbscript or
                    b"Const " in vbscript
                ):
                    return offset
        idx = code_pos + 1


def extract_script_like_bytes_from_gamedata(data):
    marker_candidates = (
        b"Option Explicit",
        b"Sub ",
        b"Function ",
        b"Const ",
    )
    marker_positions = [data.find(m) for m in marker_candidates if data.find(m) != -1]
    marker_pos = min(marker_positions) if marker_positions else -1

    runs = find_printable_runs(data, min_len=512)
    if not runs:
        return b""

    if marker_pos != -1:
        for start, end in runs:
            if start <= marker_pos < end:
                return data[marker_pos:end]

    start, end = max(runs, key=lambda r: r[1] - r[0])
    return data[start:end]


def read_vbs_text_bytes(filename):
    """Extract script-like bytes from gameData stream."""
    if not olefile.isOleFile(filename):
        raise ValueError(f"{filename} is not a valid OLE file")

    ole = olefile.OleFileIO(filename)
    chunks = []
    for stream in sorted(ole.listdir()):
        if not stream_is_gamedata(stream):
            continue
        try:
            raw = ole.openstream(stream).read()
            offset = find_code_offset_after(raw)
            if offset != -1:
                length = int.from_bytes(raw[offset:offset + 4], "little", signed=True)
                script_like = raw[offset + 4:offset + 4 + length]
            else:
                script_like = extract_script_like_bytes_from_gamedata(raw)

            if script_like:
                chunks.append(script_like)
        except Exception:
            pass
    ole.close()

    if not chunks:
        raise ValueError("No gameData stream text found")

    merged = b"\n".join(chunks).replace(b"\r\n", b"\n").replace(b"\r", b"\n").strip()
    if not merged:
        raise ValueError("gameData stream text was empty")
    return merged


def decode_ole_text_stream(ole, stream_path):
    if not ole.exists(stream_path):
        return ""
    try:
        with ole.openstream(stream_path) as f:
            data = f.read()
        return data.decode("latin-1", errors="ignore").replace("\x00", "").strip()
    except Exception:
        return ""


def read_tableinfo_metadata(filename):
    if not olefile.isOleFile(filename):
        return {}
    metadata = {}
    try:
        with olefile.OleFileIO(filename) as ole:
            for key, path in TABLEINFO_PATHS.items():
                metadata[key] = decode_ole_text_stream(ole, path)
    except Exception:
        return {}
    return metadata


def normalize_vbs_text(script_bytes):
    text = script_bytes.decode("utf-8", errors="ignore")
    lines = []
    for raw_line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        stripped = raw_line.strip()
        lower = stripped.lower()
        if lower.startswith("rem "):
            continue
        if "'" in raw_line:
            raw_line = raw_line.split("'", 1)[0]
        lines.append(raw_line)
    text = "\n".join(lines).lower()
    normalized_lines = []
    for line in text.split("\n"):
        cleaned = re.sub(r"\s+", " ", line).strip()
        if cleaned:
            normalized_lines.append(cleaned)
    return normalized_lines


def build_units_from_lines(normalized_lines):
    """
    Build logical script units so feature extraction is less sensitive to block order.
    - Function/Sub/Property blocks become one unit each
    - Non-empty non-block lines become individual units
    """
    start_re = re.compile(
        r"^\s*(public|private)?\s*(sub|function|property\s+(get|let|set))\b"
    )
    end_re = re.compile(r"^\s*end\s+(sub|function|property)\b")

    units = []
    block_lines = []
    in_block = False

    for line in normalized_lines:
        if not in_block and start_re.match(line):
            in_block = True
            block_lines = [line]
            continue

        if in_block:
            block_lines.append(line)
            if end_re.match(line):
                units.append(" ".join(block_lines))
                block_lines = []
                in_block = False
            continue

        units.append(line)

    if block_lines:
        units.append(" ".join(block_lines))

    return units


def gram_bin(gram):
    digest = hashlib.blake2b(gram.encode("utf-8"), digest_size=4).digest()
    return int.from_bytes(digest, "little") % FEATURE_BINS


def extract_features(units):
    counts = {}
    for unit in units:
        if len(unit) < NGRAM_SIZE:
            continue
        end = len(unit) - NGRAM_SIZE + 1
        for i in range(end):
            gram = unit[i:i + NGRAM_SIZE]
            idx = gram_bin(gram)
            counts[idx] = counts.get(idx, 0) + 1
    return counts


def extract_token_set(units):
    tokens = set()
    for unit in units:
        for token in re.findall(r"[a-z_][a-z0-9_]*", unit):
            if len(token) >= 3:
                tokens.add(token)
    return tokens


def extract_rom(script_text):
    # Direct literal assignment patterns.
    m = re.search(r'(?im)\b(?:c?gamename|c?optrom|\.gamename)\s*=\s*"([^"]+)"', script_text)
    if m:
        return m.group(1).strip()

    # Resolve common VPX pattern:
    #   Const RomSet = "cactjack"
    #   .GameName = RomSet
    const_map = {}
    for name, value in re.findall(
        r'(?im)^\s*const\s+([a-z_][a-z0-9_]*)\s*=\s*"([^"]+)"',
        script_text,
    ):
        const_map[name.lower()] = value.strip()

    ref = re.search(
        r'(?im)\b(?:c?gamename|c?optrom|\.gamename)\s*=\s*([a-z_][a-z0-9_]*)',
        script_text,
    )
    if ref:
        return const_map.get(ref.group(1).lower(), "")

    return ""


def get_vpsid_from_info(table_dir):
    """Read VPSId from the first .info JSON file in a table directory."""
    info_files = sorted(
        f for f in os.listdir(table_dir)
        if f.lower().endswith(".info")
    )
    if not info_files:
        print(f"[DEBUG] {os.path.basename(table_dir)}: no .info file found; VPSId not set")
        return ""

    info_path = os.path.join(table_dir, info_files[0])
    try:
        with open(info_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        vpsid = str(data.get("Info", {}).get("VPSId", "") or "")
        if not vpsid:
            print(f"[DEBUG] {os.path.basename(table_dir)}: VPSId not found in {info_path}")
        return vpsid
    except Exception:
        print(f"[DEBUG] {os.path.basename(table_dir)}: failed to parse {info_path}; VPSId not set")
        return ""


def compute_features_for_table(args):
    table_dir_name, table_dir_path, vpx_path = args
    try:
        vpsid = get_vpsid_from_info(table_dir_path)
        vbs_data = read_vbs_text_bytes(vpx_path)
        script_sha256 = hashlib.sha256(vbs_data).hexdigest()
        script_text = vbs_data.decode("utf-8", errors="ignore")
        normalized_lines = normalize_vbs_text(vbs_data)
        units = build_units_from_lines(normalized_lines)
        features = extract_features(units)
        tokens = extract_token_set(units)
        metadata = read_tableinfo_metadata(vpx_path)
        rom = extract_rom(script_text)
        if not features:
            raise ValueError("No features extracted from script")
        print(f"[OK] {table_dir_name}")
        return {
            "vpsid": vpsid,
            "table_name": table_dir_name,
            "features": features,
            "tokens": sorted(tokens),
            "script_sha256": script_sha256,
            "rom": rom,
            "metadata": metadata,
        }
    except Exception as e:
        print(f"[FAIL] {table_dir_name}: {e}")
        return None


def collect_vpx_files(root_dir):
    tasks = []
    for entry in os.listdir(root_dir):
        subdir = os.path.join(root_dir, entry)
        if os.path.isdir(subdir):
            vpx_files = [
                f for f in os.listdir(subdir)
                if f.lower().endswith(".vpx")
            ]
            if not vpx_files:
                continue
            vpx_path = os.path.join(subdir, vpx_files[0])
            tasks.append((entry, subdir, vpx_path))
    return tasks


def save_results(results, output_file):
    with open(output_file, "w", encoding="utf-8") as f:
        for item in results:
            f.write(json.dumps(item, separators=(",", ":"), sort_keys=True) + "\n")


def load_results(output_file):
    entries = []
    if not os.path.exists(output_file):
        return entries
    with open(output_file, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                item = json.loads(line)
            except Exception:
                continue
            if isinstance(item, dict):
                entries.append(item)
    return entries


def upsert_single_result(output_file, entry):
    entries = load_results(output_file)
    replaced = False

    entry_vpsid = str(entry.get("vpsid", "") or "")
    entry_name = str(entry.get("table_name", "") or "")

    for i, existing in enumerate(entries):
        existing_vpsid = str(existing.get("vpsid", "") or "")
        existing_name = str(existing.get("table_name", "") or "")

        same_vpsid = bool(entry_vpsid and existing_vpsid and entry_vpsid == existing_vpsid)
        same_name = bool(entry_name and existing_name and entry_name == existing_name)
        if same_vpsid or same_name:
            entries[i] = entry
            replaced = True
            break

    if not replaced:
        entries.append(entry)

    save_results(entries, output_file)
    return replaced


def append_only_new_results(output_file, new_entries):
    existing = load_results(output_file)
    existing_vpsids = {
        str(e.get("vpsid", "") or "")
        for e in existing
        if str(e.get("vpsid", "") or "")
    }
    existing_names = {
        str(e.get("table_name", "") or "")
        for e in existing
        if str(e.get("table_name", "") or "")
    }

    added = 0
    skipped = 0
    merged = list(existing)

    for entry in new_entries:
        vpsid = str(entry.get("vpsid", "") or "")
        table_name = str(entry.get("table_name", "") or "")
        exists = (
            (vpsid and vpsid in existing_vpsids) or
            (table_name and table_name in existing_names)
        )
        if exists:
            skipped += 1
            continue

        merged.append(entry)
        added += 1
        if vpsid:
            existing_vpsids.add(vpsid)
        if table_name:
            existing_names.add(table_name)

    save_results(merged, output_file)
    return added, skipped, len(merged)


def resolve_single_task(vpx_file):
    path = pathlib.Path(vpx_file).expanduser().resolve()
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")
    if not path.is_file():
        raise ValueError(f"Not a file: {path}")
    if path.suffix.lower() != ".vpx":
        raise ValueError(f"Not a .vpx file: {path}")

    table_dir_path = str(path.parent)
    # For single-file mode, table name defaults to file stem.
    table_dir_name = path.stem
    return (table_dir_name, table_dir_path, str(path))


def main():
    parser = argparse.ArgumentParser(
        description="Build VPX script feature index."
    )
    parser.add_argument(
        "--add",
        metavar="FILE.vpx",
        help="Add or update a single VPX file entry in the index",
    )
    parser.add_argument(
        "-o",
        "--output",
        default=OUTPUT_FILE,
        help=f"Output index file (default: {OUTPUT_FILE})",
    )
    args = parser.parse_args()

    if args.add:
        task = resolve_single_task(args.add)
        print(f"Adding single table: {task[2]}")
        result = compute_features_for_table(task)
        if result is None:
            raise SystemExit(1)
        replaced = upsert_single_result(args.output, result)
        action = "Updated" if replaced else "Added"
        print(f"{action} entry in {args.output}")
        return

    print(f"Using {cpu_count()} CPU cores")
    tasks = collect_vpx_files(TABLES_ROOT)
    print(f"Found {len(tasks)} tables")

    with Pool(processes=cpu_count()) as pool:
        results = pool.map(compute_features_for_table, tasks)

    results = [r for r in results if r is not None]
    added, skipped, total = append_only_new_results(args.output, results)
    print(
        f"\nIndex updated: +{added} new, {skipped} already existed, "
        f"{total} total entries in {args.output}"
    )


if __name__ == "__main__":
    main()
