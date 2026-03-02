# VPX Script Similarity (Hybrid Script + Metadata Scoring)

This project compares Visual Pinball X (`.vpx`) tables by extracting script text from the OLE `GameStg/GameData` stream and scoring similarity with a hybrid model:

1. TF-IDF cosine first-pass retrieval
2. Hybrid rerank on top candidates using:
   - token Jaccard
   - table metadata similarity
   - ROM similarity
   - exact script hash / VPSId boosts

## Files

- `vpxbuild.py`: Builds the searchable index file (`tables-simdb.txt`)
- `vpxcompare.py`: Compares one input `.vpx` against the index
- `tables-simdb.txt`: Index file (JSON Lines format)

## Why this approach

A single signal is not enough for VPX matching:

- Whole-file binary similarity is noisy because OLE contains many non-script assets.
- Script-only similarity can still mis-rank when code is refactored, reordered, or partially shared.
- Metadata and ROM identity often carry strong truth signals that script cosine alone can miss.

This implementation uses a hybrid approach:

- Script similarity for broad behavioral closeness
- Metadata/ROM signals for identity and tie-breaking
- Exact hash/ID boosts for high-confidence matches

## How script extraction works

For each `.vpx` file:

1. Open OLE container.
2. Locate `gameData` stream (case-insensitive path match).
3. Try to extract script using the `CODE + length` format:
   - Find `b"CODE"`
   - Read next 4 bytes as little-endian signed length
   - Slice exactly that many bytes as VBScript payload
4. If that fails, fallback to a heuristic printable-text extraction.
5. Normalize line endings.

## ROM extraction

ROM is extracted from script using multiple patterns:

- Direct assignment:
  - `GameName = "romname"`
  - `OptRom = "romname"`
  - `.GameName = "romname"`
- Constant indirection:
  - `Const RomSet = "cactjack"`
  - `GameName = RomSet` (or `.GameName = RomSet`)

## Text normalization

Before vectorization, script text is normalized to reduce noise:

- Decode as UTF-8 (`errors="ignore"`)
- Lowercase all text
- Remove full-line `REM ...` comments
- Strip trailing `' ...` inline comments
- Collapse whitespace runs to single spaces

## Order robustness

Feature extraction is done per logical script unit, not across one fully concatenated script string:

- `Sub` / `Function` / `Property` blocks are grouped as units
- Non-block lines are treated as individual units

N-grams are generated within each unit, so reordering function blocks does not create artificial cross-boundary n-gram changes.

## Feature representation

The normalized script is converted into hashed character n-grams:

- N-gram size: `4` (`NGRAM_SIZE = 4`)
- Hashed bins: `4096` (`FEATURE_BINS = 4096`)
- Output per table: sparse `{bin_index: count}` map

This gives a compact bag-of-ngrams representation that is robust to small edits.

## Scoring (hybrid rerank)

### Stage 1: TF-IDF cosine (candidate retrieval)

### TF (Term Frequency)
Within each table script, each n-gram bin gets a frequency score.

This code uses a normalized TF:

- `tf = 0.5 + 0.5 * (count / max_count_in_doc)`

So values are in `[0.5, 1.0]` for present terms.

### IDF (Inverse Document Frequency)
Across all indexed tables:

- Rare n-grams get higher weight
- Very common n-grams get lower weight

Formula used:

- `idf = log((N + 1) / (df + 1)) + 1`

Where:
- `N` = number of indexed tables
- `df` = number of tables containing that n-gram

### TF-IDF vector
Each feature weight is:

- `tfidf = tf * idf`

### Cosine similarity
Compare query vector with each indexed table:

- `cosine = dot(query, doc) / (||query|| * ||doc||)`

Interpretation:

- `1.0` = extremely similar script profile
- `0.0` = little shared weighted content
- Higher score = better match

### Stage 2: Hybrid rerank (top-K only)

For top cosine candidates, the comparer blends multiple signals:

- Token Jaccard on normalized script tokens
- Metadata similarity from `tableinfo/*`:
  - table name, manufacturer, year, author, table version
- ROM similarity from script (`GameName` / `OptRom`)

Current final blend in `vpxcompare.py`:

- `final = 0.60*cosine + 0.15*tokens + 0.15*metadata + 0.10*rom`

Exact boosts:

- `+1.0` for exact script SHA-256 match
- `+0.25` for exact non-empty VPSId match
- `+0.15` for exact normalized ROM match

Additional ranking rule:

- Exact ROM matches are guaranteed to be included in the rerank pool.
- If exact ROM matches exist but none land in top-N by score, the best exact-ROM candidate is forced into top-N.

## Index file format (`tables-simdb.txt`)

Despite the filename, this is now **JSONL** (one JSON object per line), not TLSH CSV.

Each line looks like:

```json
{"features":{"12":4,"980":2,...},"table_name":"Table Name","vpsid":"AbCd1234","tokens":["sub","leftflipper",...],"script_sha256":"...","rom":"afm_113","metadata":{"table_name_meta":"Attack From Mars","manufacturer":"Bally","year":"1995","author":"...","table_version":"..."}}
```

## Usage

## 1) Build index

```bash
python3 vpxbuild.py
```

Defaults:

- Reads table directories under `/home/superhac/tables`
- Uses `tables-simdb.txt` in current directory
- Appends only new entries (does not wipe existing index by default)
- Existing entries are considered duplicates by `vpsid` or `table_name`

Add/update one table without full scan:

```bash
python3 vpxbuild.py --add "/path/to/Table.vpx"
```

## 2) Compare one table

```bash
python3 vpxcompare.py "/path/to/file.vpx"
```

Optional top-N results:

```bash
python3 vpxcompare.py "/path/to/file.vpx" 10
```

Output example:

```text
===== Most Similar Tables =====
HhMnyw53 | 1-2-3 (Automaticos 1973)  |  Final: 0.8123  |  Cosine: 0.8421  |  Tokens: 0.7428  |  Meta: 0.9000  |  ROM: 1.0000
...
```

## Important notes

- Rebuild the index after any extraction/normalization/feature changes.
- `tables-simdb.txt` name is legacy; content is JSONL feature index.
- If a VPX lacks readable `gameData` script content, it is skipped with `[FAIL]`.

## Tuning knobs

You can tune in both scripts:

- `NGRAM_SIZE`:
  - Smaller (3) = more tolerant, less specific
  - Larger (5) = more specific, less tolerant
- `FEATURE_BINS`:
  - Larger bins reduce hash collisions, increase memory/file size
- `SECOND_PASS_TOP_K` (in `vpxcompare.py`):
  - Number of first-pass cosine candidates considered for hybrid rerank
- `SCRIPT_WEIGHT`, `TOKEN_WEIGHT`, `METADATA_WEIGHT`, `ROM_WEIGHT` (in `vpxcompare.py`):
  - Final blend between individual scoring signals

When changing these, rebuild index before comparing.
