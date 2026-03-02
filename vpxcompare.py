#!/usr/bin/env python3
import sys
import os
import re
import math
import json
import hashlib
import argparse
from difflib import SequenceMatcher
import olefile

HASH_FILE = "tables-simdb.txt"
TOP_N = 3
NGRAM_SIZE = 4
FEATURE_BINS = 4096
SECOND_PASS_TOP_K = 30
SCRIPT_WEIGHT = 0.60
TOKEN_WEIGHT = 0.15
METADATA_WEIGHT = 0.15
ROM_WEIGHT = 0.10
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


def get_vpsid_from_info_for_vpx(vpx_file):
    table_dir = os.path.dirname(vpx_file)
    if not table_dir:
        return ""
    try:
        info_files = sorted(
            f for f in os.listdir(table_dir) if f.lower().endswith(".info")
        )
    except Exception:
        return ""
    if not info_files:
        return ""
    info_path = os.path.join(table_dir, info_files[0])
    try:
        with open(info_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return str(data.get("Info", {}).get("VPSId", "") or "")
    except Exception:
        return ""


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


def compute_script_representation(filename):
    vbs_data = read_vbs_text_bytes(filename)
    script_sha256 = hashlib.sha256(vbs_data).hexdigest()
    script_text = vbs_data.decode("utf-8", errors="ignore")
    normalized_lines = normalize_vbs_text(vbs_data)
    units = build_units_from_lines(normalized_lines)
    features = extract_features(units)
    if not features:
        raise ValueError("No features extracted from script")
    tokens = extract_token_set(units)
    metadata = read_tableinfo_metadata(filename)
    rom = extract_rom(script_text)
    vpsid = get_vpsid_from_info_for_vpx(filename)
    return {
        "features": features,
        "tokens": tokens,
        "metadata": metadata,
        "rom": rom,
        "script_sha256": script_sha256,
        "vpsid": vpsid,
    }


def load_entries(filename):
    entries = []
    if not os.path.exists(filename):
        raise FileNotFoundError(f"{filename} not found")

    with open(filename, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                item = json.loads(line)
            except Exception:
                continue
            if not isinstance(item, dict):
                continue
            if "table_name" not in item or "features" not in item:
                continue
            raw_features = item["features"]
            if not isinstance(raw_features, dict):
                continue
            features = {}
            for k, v in raw_features.items():
                try:
                    idx = int(k)
                    cnt = int(v)
                    if cnt > 0:
                        features[idx] = cnt
                except Exception:
                    continue
            if not features:
                continue
            label = item["table_name"]
            table_name = item["table_name"]
            vpsid = str(item.get("vpsid", "") or "")
            if vpsid:
                label = f"{vpsid} | {label}"
            raw_tokens = item.get("tokens", [])
            if isinstance(raw_tokens, list):
                token_set = {str(t) for t in raw_tokens}
            else:
                token_set = set()
            raw_metadata = item.get("metadata", {})
            metadata = raw_metadata if isinstance(raw_metadata, dict) else {}
            rom = str(item.get("rom", "") or "")
            script_sha256 = str(item.get("script_sha256", "") or "")
            entries.append(
                {
                    "label": label,
                    "table_name": table_name,
                    "vpsid": vpsid,
                    "features": features,
                    "tokens": token_set,
                    "metadata": metadata,
                    "rom": rom,
                    "script_sha256": script_sha256,
                }
            )

    return entries


def compute_idf(entries):
    n_docs = len(entries)
    df = {}
    for item in entries:
        for idx in item["features"].keys():
            df[idx] = df.get(idx, 0) + 1
    idf = {idx: (math.log((n_docs + 1) / (count + 1)) + 1.0) for idx, count in df.items()}
    return idf, n_docs


def to_tfidf_vector(counts, idf, n_docs):
    if not counts:
        return {}, 0.0
    max_tf = max(counts.values())
    vec = {}
    for idx, count in counts.items():
        tf = 0.5 + 0.5 * (count / max_tf)
        idf_val = idf.get(idx, math.log((n_docs + 1) / 1.0) + 1.0)
        vec[idx] = tf * idf_val
    norm = math.sqrt(sum(v * v for v in vec.values()))
    return vec, norm


def cosine_similarity(vec_a, norm_a, vec_b, norm_b):
    if norm_a == 0.0 or norm_b == 0.0:
        return 0.0
    if len(vec_a) > len(vec_b):
        vec_a, vec_b = vec_b, vec_a
    dot = 0.0
    for idx, val in vec_a.items():
        dot += val * vec_b.get(idx, 0.0)
    return dot / (norm_a * norm_b)


def cosine_first_pass(query_features, entries):
    idf, n_docs = compute_idf(entries)
    query_vec, query_norm = to_tfidf_vector(query_features, idf, n_docs)
    if query_norm == 0.0:
        return []

    results = []
    for item in entries:
        doc_vec, doc_norm = to_tfidf_vector(item["features"], idf, n_docs)
        cosine = cosine_similarity(query_vec, query_norm, doc_vec, doc_norm)
        results.append(
            {
                "entry": item,
                "cosine": cosine,
            }
        )

    results.sort(key=lambda x: x["cosine"], reverse=True)
    return results


def jaccard_similarity(a, b):
    if not a and not b:
        return 1.0
    if not a or not b:
        return 0.0
    union = a | b
    if not union:
        return 0.0
    return len(a & b) / len(union)


def normalize_text_value(value):
    value = str(value or "").strip().lower()
    value = re.sub(r"\s+", " ", value)
    return value


def text_similarity(a, b):
    a = normalize_text_value(a)
    b = normalize_text_value(b)
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b).ratio()


def parse_name_manufacturer_year(text):
    if not text:
        return {}
    s = str(text).strip()
    if s.lower().endswith(".vpx"):
        s = s[:-4].strip()
    m = re.match(r"^(.+?) \(([^()]+) (\d{4})\)$", s)
    if not m:
        return {}
    return {
        "table_name_meta": m.group(1).strip(),
        "manufacturer": m.group(2).strip(),
        "year": m.group(3).strip(),
    }


def effective_metadata(meta, fallback_text):
    base = dict(meta or {})
    fallback = parse_name_manufacturer_year(fallback_text)
    for key, val in fallback.items():
        if not base.get(key):
            base[key] = val
    return base


def metadata_similarity(query_meta, cand_meta):
    pairs = (
        ("table_name_meta", 0.45),
        ("manufacturer", 0.25),
        ("year", 0.15),
        ("author", 0.10),
        ("table_version", 0.05),
    )
    score = 0.0
    used_weight = 0.0
    for key, weight in pairs:
        qv = query_meta.get(key, "")
        cv = cand_meta.get(key, "")
        if not qv or not cv:
            continue
        score += weight * text_similarity(qv, cv)
        used_weight += weight
    if used_weight == 0.0:
        return 0.0
    return score / used_weight


def rom_similarity(query_rom, cand_rom):
    q = normalize_text_value(query_rom)
    c = normalize_text_value(cand_rom)
    if not q or not c:
        return 0.0
    if q == c:
        return 1.0
    if q in c or c in q:
        return 0.7
    return text_similarity(q, c) * 0.5


def exact_rom_match(query_rom, cand_rom):
    q = normalize_text_value(query_rom)
    c = normalize_text_value(cand_rom)
    return bool(q and c and q == c)


def hybrid_rerank(query, first_pass_results, top_n):
    if not first_pass_results:
        return []

    rerank_pool = first_pass_results[:max(top_n, SECOND_PASS_TOP_K)]
    # Guarantee exact ROM matches are considered even if cosine-first pass is low.
    seen_keys = {
        (row["entry"]["table_name"], row["entry"].get("vpsid", ""))
        for row in rerank_pool
    }
    for row in first_pass_results:
        entry = row["entry"]
        key = (entry["table_name"], entry.get("vpsid", ""))
        if key in seen_keys:
            continue
        if exact_rom_match(query["rom"], entry["rom"]):
            rerank_pool.append(row)
            seen_keys.add(key)

    scored = []
    for row in rerank_pool:
        entry = row["entry"]
        cosine = row["cosine"]
        token_jaccard = jaccard_similarity(query["tokens"], entry["tokens"])
        query_meta = effective_metadata(query["metadata"], "")
        entry_meta = effective_metadata(entry["metadata"], entry["table_name"])
        meta_sim = metadata_similarity(query_meta, entry_meta)
        rom_sim = rom_similarity(query["rom"], entry["rom"])
        rom_exact = exact_rom_match(query["rom"], entry["rom"])

        final = (
            (SCRIPT_WEIGHT * cosine) +
            (TOKEN_WEIGHT * token_jaccard) +
            (METADATA_WEIGHT * meta_sim) +
            (ROM_WEIGHT * rom_sim)
        )

        # Exact matches should win regardless of fuzzy score.
        if query["script_sha256"] and entry["script_sha256"] == query["script_sha256"]:
            final += 1.0
        if query["vpsid"] and entry["vpsid"] and query["vpsid"] == entry["vpsid"]:
            final += 0.25
        if rom_exact:
            final += 0.15

        scored.append(
            {
                "label": entry["label"],
                "final": final,
                "cosine": cosine,
                "jaccard": token_jaccard,
                "meta": meta_sim,
                "rom": rom_sim,
                "rom_exact": rom_exact,
            }
        )

    scored.sort(key=lambda x: x["final"], reverse=True)
    top = scored[:top_n]

    # Hard guarantee: if exact ROM matches exist, keep at least one in top-N.
    exact_rom_candidates = [r for r in scored if r["rom_exact"]]
    if exact_rom_candidates and not any(r["rom_exact"] for r in top):
        best_rom = exact_rom_candidates[0]
        if top:
            non_rom = [r for r in top if not r["rom_exact"]]
            if non_rom:
                worst_non_rom = min(non_rom, key=lambda r: r["final"])
                top = [r for r in top if r is not worst_non_rom]
                top.append(best_rom)
        else:
            top = [best_rom]

    top.sort(key=lambda x: x["final"], reverse=True)
    return top[:top_n]


def main():
    parser = argparse.ArgumentParser(
        description="Compare a VPX file against the script feature index."
    )
    parser.add_argument("vpx_file", help="Input .vpx file to compare")
    parser.add_argument(
        "top_n",
        nargs="?",
        type=int,
        default=TOP_N,
        help=f"Number of top matches to print (default: {TOP_N})",
    )
    args = parser.parse_args()

    vpx_file = args.vpx_file
    top_n = args.top_n

    print("Extracting query script + metadata features...")
    query = compute_script_representation(vpx_file)
    query["source"] = vpx_file

    print("Loading stored feature index...")
    entries = load_entries(HASH_FILE)

    print("Finding most similar tables (hybrid rerank)...\n")
    first_pass = cosine_first_pass(query["features"], entries)
    matches = hybrid_rerank(query, first_pass, top_n)

    print("===== Most Similar Tables =====")
    for row in matches:
        print(
            f"{row['label']}  |  Final: {row['final']:.4f}  |  "
            f"Cosine: {row['cosine']:.4f}  |  Tokens: {row['jaccard']:.4f}  |  "
            f"Meta: {row['meta']:.4f}  |  ROM: {row['rom']:.4f}"
        )

    if matches:
        print("\nBest match:", matches[0]["label"])
    else:
        print("No matches found.")


if __name__ == "__main__":
    main()
