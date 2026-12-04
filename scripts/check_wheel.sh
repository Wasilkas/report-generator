#!/usr/bin/env bash
# Exercise the sdist-built wheel as an installed CLI and Python library user.
# Usage: check_wheel.sh [DIST_DIR]
# With DIST_DIR, check the single wheel already there and build nothing.
set -euo pipefail
project=$(cd "$(dirname "$0")/.." && pwd)
dist=
if [ "$#" -gt 0 ]; then
    dist=$(cd "$1" && pwd)
    wheels=("$dist"/*.whl)
    if [ "${#wheels[@]}" -ne 1 ] || [ ! -f "${wheels[0]}" ]; then
        echo "check_wheel.sh: $dist must contain exactly one *.whl" >&2
        exit 1
    fi
fi
scratch=$(mktemp -d)
trap 'rm -rf -- "$scratch"' EXIT
cd "$scratch"
unset PYTHONPATH MYPYPATH

# By default uv build creates the sdist first, then builds the wheel from it.
if [ -z "$dist" ]; then
    dist="$scratch/dist"
    uv build "$project" --out-dir "$dist"
fi
# The lowest and the highest Python version the package supports.
for version in 3.12 3.13; do
    mkdir "$scratch/$version"
    cd "$scratch/$version"
    uv venv --python "$version" venv
    python="$PWD/venv/bin/python"
    uv pip install --python "$python" --no-deps "$dist"/*.whl
    # Treat the wheel's own runtime requirements as direct inputs to the resolver.
    "$python" -Ic 'from importlib.metadata import requires; print(*requires("digital-metrics-generator"), sep="\n")' > requirements.txt
    uv pip install --python "$python" --resolution lowest-direct -r requirements.txt
    uv pip check --python "$python"
    venv/bin/generate-report --help >/dev/null
    "$python" -Im report_generator.cli --help >/dev/null
    "$python" -I - <<'PY'
import re
from importlib.metadata import metadata, requires, version
from importlib.resources import files
import pandas as pd

from report_generator.config import Config

assert files("report_generator").joinpath("py.typed").is_file()
package = metadata("digital-metrics-generator")
assert package["Name"] == "digital-metrics-generator", package["Name"]
description = package["Description"]
assert package.get_all("License-File") == ["LICENSE"], package.get_all("License-File")
assert package.get("Author-email") is None and package.get("Maintainer-email") is None
# PyPI serves the description from pypi.org, so a relative target is a dead link there,
# and it shows a mermaid fence as source text.
assert not re.search(r"\]\((?!https?://|mailto:|#)", description), "relative link in the PyPI description"
assert "```mermaid" not in description
# The link rewrite also turns a relative image into a GitHub page URL, which PyPI cannot show.
assert not re.search(r"!\[[^\]]*\]\([^)]*/blob/", description), "image in the PyPI description points at a GitHub page"
assert f"/blob/v{version('digital-metrics-generator')}/" in description
assert not [line for line in requires("digital-metrics-generator") or [] if " @ " in line], "direct reference in Requires-Dist"

# The bundled YAML files are read at run time; the rest needs no data outside the wheel.
assert Config.default().min_train_count == 20
columns = {
    "": ["cat", "dog", "rare"],
    "confidence": [0.5, 0.4, 0.3],
    "precision": [0.9, 0.8, 0.7],
    "recall": [0.9, 0.8, 0.7],
    "f1_score": [0.9, 0.8, 0.7],
    "perebrak": [0.1, 0.2, 0.3],
    "nedobrak": [0.1, 0.2, 0.3],
    "Количество примеров train": [100, 50, 5],
    "Количество примеров test": [30, 20, 5],
    "Количество примеров val": [20, 10, 5],
}
pd.DataFrame(columns).to_excel("model_new.xlsx", index=False)
pd.DataFrame(columns).to_excel("model_prod.xlsx", index=False)
PY
    # pandas 2 announces a concat dtype rule that pandas 3 applies; the unit suite ignores it too.
    ignore_concat="ignore:The behavior of DataFrame concatenation:FutureWarning"
    PYTHONWARNINGS="$ignore_concat" venv/bin/generate-report dev model_new.xlsx model_prod.xlsx report_dev.xlsx
    "$python" -I -W "$ignore_concat" -m report_generator.cli business model_new.xlsx model_prod.xlsx report_business.xlsx
    "$python" -I - <<'PY'
from openpyxl import load_workbook

dev = load_workbook("report_dev.xlsx").sheetnames
business = load_workbook("report_business.xlsx").sheetnames
assert "Сравнение" in dev and "Удаленные классы" in dev, dev
assert business == ["Новая модель", "Прод модель", "Сравнение", "Вердикт", "Удаленные классы"], business
PY
done
