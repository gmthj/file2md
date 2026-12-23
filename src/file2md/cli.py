import argparse
import glob
import os
import sys
from concurrent.futures import ProcessPoolExecutor

from . import __version__
from .converter import convert, is_supported

MAX_JOBS = 8


def _fail(message: str):
    print(f"Error: {message}", file=sys.stderr)
    sys.exit(1)


def _scan_directory(path):
    for root, dirs, filenames in os.walk(path):
        dirs.sort()
        for filename in sorted(filenames):
            # "~$" files are the lock files of open Office documents
            if is_supported(filename) and not filename.startswith("~$"):
                yield os.path.join(root, filename)


def collect_files(paths) -> list:
    files = []
    for path in paths:
        if os.path.isfile(path):
            files.append(path)
        elif os.path.isdir(path):
            files.extend(_scan_directory(path))
        else:
            # Windows shells pass wildcards through unexpanded
            matches = sorted(filter(os.path.isfile, glob.glob(path, recursive=True)))
            if not matches:
                _fail(f"'{path}' not found")
            files.extend(filter(is_supported, matches))
    unique = {}
    for filepath in files:
        unique.setdefault(os.path.abspath(filepath), filepath)
    return list(unique.values())


def _positive_int(value: str) -> int:
    number = int(value)
    if number < 1:
        raise argparse.ArgumentTypeError("must be at least 1")
    return number


def _parse_args():
    parser = argparse.ArgumentParser(
        prog="file2md", description="Convert files to lightweight Markdown"
    )
    parser.add_argument("paths", nargs="+", help="files, directories or wildcards to convert")
    parser.add_argument("-o", "--output", help="output file path (only for a single file)")
    parser.add_argument(
        "--stdout", action="store_true", help="print to stdout instead of writing files"
    )
    parser.add_argument(
        "-j", "--jobs", type=_positive_int,
        help="files to convert at the same time (default: depends on files and CPU cores)",
    )
    parser.add_argument("--no-ocr", action="store_true", help="do not read text in images")
    parser.add_argument(
        "--ocr-lang", metavar="LANG",
        help="Tesseract language(s), e.g. deu or eng+fra (default: eng)",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return parser.parse_args()


def _configure_ocr(enabled, lang, workers):
    from .converters.ocr import configure

    configure(enabled, lang, workers)


def _try_convert(filepath):
    """Return (markdown, error); exactly one of them is None."""
    try:
        return convert(filepath), None
    except Exception as e:
        return None, str(e) or type(e).__name__


def _convert_all(files, jobs, ocr_enabled, ocr_lang):
    """Yield (filepath, markdown, error) in input order."""
    cpus = os.cpu_count() or 1
    # Starting a process costs about as much as converting one or two small files
    jobs = min(jobs or min(cpus, MAX_JOBS, (len(files) + 1) // 2), len(files))
    if jobs == 1:
        if not ocr_enabled or ocr_lang:
            _configure_ocr(ocr_enabled, ocr_lang, None)
        for filepath in files:
            yield (filepath, *_try_convert(filepath))
        return

    ocr_workers = max(1, min(cpus // jobs, 8))
    with ProcessPoolExecutor(
        jobs, initializer=_configure_ocr, initargs=(ocr_enabled, ocr_lang, ocr_workers)
    ) as pool:
        futures = [pool.submit(_try_convert, filepath) for filepath in files]
        try:
            for i, filepath in enumerate(files):
                try:
                    result = futures[i].result()
                except Exception as e:  # the worker process died
                    result = None, str(e)
                futures[i] = None  # free the text once it has been written
                yield (filepath, *result)
        finally:
            pool.shutdown(wait=False, cancel_futures=True)


def _write(path, text):
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)


def main():
    args = _parse_args()

    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")

    files = collect_files(args.paths)
    if not files:
        _fail("no supported files found")
    if args.output and len(files) > 1:
        _fail("-o/--output can only be used with a single file")

    failed = 0
    for filepath, md, error in _convert_all(files, args.jobs, not args.no_ocr, args.ocr_lang):
        if error is None:
            try:
                if args.stdout:
                    line = "=" * 60
                    header = f"\n{line}\n## {filepath}\n{line}\n" if len(files) > 1 else ""
                    print(f"{header}{md}", flush=True)
                else:
                    out_path = args.output or filepath + ".md"
                    _write(out_path, md)
                    print(f"Converted: {filepath} -> {out_path}", flush=True)
            except OSError as e:
                error = str(e)
        if error is not None:
            print(f"Error converting {filepath}: {error}", file=sys.stderr)
            failed += 1

    if failed:
        if len(files) > 1:
            print(f"{failed} of {len(files)} files failed", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
