#!/usr/bin/env python3
import argparse


def iter_non_empty_lines(path):
    with open(path, "r", encoding="utf-8") as f:
        for raw in f:
            line = raw.rstrip("\n")
            if line.strip():
                yield line


def merge_unique_lines(file_a, file_b):
    seen = set()
    merged = []

    for path in (file_a, file_b):
        for line in iter_non_empty_lines(path):
            if line in seen:
                continue
            seen.add(line)
            merged.append(line)

    return merged


def main():
    parser = argparse.ArgumentParser(
        description="Merge two tables-simdb.txt index files, keeping only unique lines."
    )
    parser.add_argument("file_a", help="First input index file")
    parser.add_argument("file_b", help="Second input index file")
    parser.add_argument(
        "-o",
        "--output",
        default="tables-simdb-merged.txt",
        help="Output file path (default: tables-simdb-merged.txt)",
    )
    args = parser.parse_args()

    merged_lines = merge_unique_lines(args.file_a, args.file_b)

    with open(args.output, "w", encoding="utf-8") as out:
        for line in merged_lines:
            out.write(line + "\n")

    print(f"Wrote {len(merged_lines)} unique lines to {args.output}")


if __name__ == "__main__":
    main()
