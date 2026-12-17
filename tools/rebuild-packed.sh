#!/usr/bin/env bash
# Optional packaging without Excel. Requires Python 3, Go and an existing xlflow checkout.
set -euo pipefail
if [[ $# != 2 ]]; then echo 'Usage: bash tools/rebuild-packed.sh /path/to/xlflow /new/path/Clinic-Desk.xlsm' >&2; exit 2; fi
root=$(cd "$(dirname "$0")/.." && pwd)
xlflow=$(cd "$1" && pwd)
out=$(cd "$(dirname "$2")" && pwd)/$(basename "$2")
[[ "$out" == *.xlsm && ! -e "$out" ]] || { echo 'Output must be a new .xlsm file.' >&2; exit 2; }
rev=$(git -C "$xlflow" rev-parse HEAD)
[[ "$rev" == e01d6733cd94e39ef1fb433248d61a0525c93995 ]] || { echo 'Use the xlflow revision pinned in this script.' >&2; exit 2; }
dr=$(mktemp -d "$xlflow/clinic-pack.XXXXXX")
trap 'rm -rf -- "$dr"' EXIT
cp "$root/tools/pack.go" "$dr/main.go"
python3 "$root/tools/form_spec.py" > "$dr/form.json"
(cd "$xlflow" && go run "$dr/main.go" "$root" "$dr/form.json" "$out")
