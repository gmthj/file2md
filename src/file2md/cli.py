import argparse
import os
import sys

from .converter import convert, is_supported


def collect_files(paths):
    files = []
    for path in paths:
        if os.path.isfile(path):
            files.append(path)
        elif os.path.isdir(path):
            for root, dirs, filenames in os.walk(path):
                dirs.sort()
                for filename in sorted(filenames):
                    if filename.startswith("~$"):  # lock file of an open Office document
                        continue
                    filepath = os.path.join(root, filename)
                    if is_supported(filepath):
                        files.append(filepath)
        else:
            print(f"Error: '{path}' not found", file=sys.stderr)
            sys.exit(1)
    return files


def main():
    parser = argparse.ArgumentParser(
        description="Convert files to lightweight Markdown"
    )
    parser.add_argument(
        "paths",
        nargs="+",
        help="Files or directories to convert",
    )
    parser.add_argument(
        "-o", "--output",
        help="Output file path (only valid for single-file input)",
    )
    parser.add_argument(
        "--stdout",
        action="store_true",
        help="Print output to stdout instead of writing files",
    )
    args = parser.parse_args()

    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")

    files = collect_files(args.paths)
    if not files:
        print("Error: no supported files found", file=sys.stderr)
        sys.exit(1)

    if args.output and len(files) > 1:
        print("Error: -o/--output can only be used with a single file", file=sys.stderr)
        sys.exit(1)

    failed = 0
    for filepath in files:
        try:
            md = convert(filepath)
        except Exception as e:
            print(f"Error converting {filepath}: {e}", file=sys.stderr)
            failed += 1
            continue

        if args.stdout:
            header = f"\n{'='*60}\n## {filepath}\n{'='*60}\n" if len(files) > 1 else ""
            print(f"{header}{md}")
        elif args.output:
            with open(args.output, "w", encoding="utf-8") as f:
                f.write(md)
        else:
            out_path = filepath + ".md"
            with open(out_path, "w", encoding="utf-8") as f:
                f.write(md)
            print(f"Converted: {filepath} -> {out_path}")

    if failed:
        if len(files) > 1:
            print(f"{failed} of {len(files)} files failed", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
