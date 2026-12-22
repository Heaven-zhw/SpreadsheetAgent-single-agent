"""Create the materialized clean SpreadsheetBench datasets in ``src/data``.

The clean releases reuse the original task files and remove the IDs listed
below.  Metadata is filtered from the corresponding full metadata file, so
the clean datasets can be used by the normal inference and evaluation code.
"""
import argparse
import json
import shutil
from pathlib import Path


SRC = Path(__file__).resolve().parent
DATA_ROOT = SRC / "data"

EXCLUDED_ALL_912 = set("""
102-20 10281 105-13 105-24 118-10 118-8 124-9 131-38 13284 14207
151-13 15825 1726 189-9 19-7 191-40 2015 203-15 208-20 23-28
237-21 239-15 248-48 249-48 263-1 281-14 298-22 30468 30709 31745
32023 33094 33157 34435 353-50 355-29 370-43 37900 395-48 39903
39931 404-14 408-5 413-15 41589 42110 42354 42897 430-1 44296
44389 444-14 444-27 45181 45738 46646 47741 48257 48930 48968
49237 493-5 49667 50179 50250 510-3 51354 51894 51958 52050
524-31 52450 52541 53-12 53062 53117 53860 54144 54238 54337
54590 54640 54667 55392 55667 56597 566-40 56953 56996 57376
57448 575-25 57928 58523 58613 58656 58781 59643 59734 59787
59884 59902 601-4 62-3 70-3 84-40 9569 99-24 CF_18814 CF_3575
CF_3712 CF_6540
""".split())

EXCLUDED_VERIFIED_400 = set("""
105-24 32023 33157 39903 41589 42354 44389 46646 48257 49237
49667 50250 51354 52050 524-31 52541 54144 54590 54667 56225
56786 59734 59884 59902
""".split())

DATASETS = {
    "all_912_clean": {
        "metadata": "spreadsheet.json",
        "source_dir": "spreadsheet",
        "output_metadata": "spreadsheet_clean.json",
        "output_dir": "spreadsheet_clean",
        "excluded": EXCLUDED_ALL_912,
        "expected_count": 800,
    },
    "verified_400_clean": {
        "metadata": "spreadsheet_400.json",
        "source_dir": "spreadsheet_400",
        "output_metadata": "spreadsheet_400_clean.json",
        "output_dir": "spreadsheet_400_clean",
        "excluded": EXCLUDED_VERIFIED_400,
        "expected_count": 376,
    },
}


def create_dataset(name, data_root=DATA_ROOT, overwrite=False):
    config = DATASETS[name]
    data_root = Path(data_root)
    records = json.loads((data_root / config["metadata"]).read_text())
    selected = [record for record in records if str(record["id"]) not in config["excluded"]]
    if len(selected) != config["expected_count"]:
        raise ValueError(f"{name}: expected {config['expected_count']} records, got {len(selected)}")

    source = data_root / config["source_dir"]
    destination = data_root / config["output_dir"]
    output_metadata = data_root / config["output_metadata"]
    if (destination.exists() or output_metadata.exists()) and not overwrite:
        raise FileExistsError(
            f"{name} already exists; pass --overwrite to replace it"
        )
    if destination.exists():
        shutil.rmtree(destination)
    destination.mkdir(parents=True)

    for record in selected:
        task_id = str(record["id"])
        shutil.copytree(source / task_id, destination / task_id)
    output_metadata.write_text(
        json.dumps(selected, ensure_ascii=False, indent=2) + "\n"
    )
    return len(selected)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--data-root", type=Path, default=DATA_ROOT)
    parser.add_argument("--dataset", choices=["all_912_clean", "verified_400_clean", "both"],
                        default="both")
    parser.add_argument("--overwrite", action="store_true")
    args = parser.parse_args()
    names = list(DATASETS) if args.dataset == "both" else [args.dataset]
    for name in names:
        count = create_dataset(name, args.data_root, args.overwrite)
        print(f"{name}: {count} tasks")


if __name__ == "__main__":
    main()
