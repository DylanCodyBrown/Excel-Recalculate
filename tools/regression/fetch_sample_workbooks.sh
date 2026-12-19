#!/usr/bin/env bash
# Fetch the precalculated sample workbooks listed in sample-workbooks.md
# into a folder outside this repository. Development tool only.
#
# Usage: tools/regression/fetch_sample_workbooks.sh /path/to/destination
set -euo pipefail

destination="${1:?give a destination folder outside the repository}"
mkdir -p "$destination"

fetch_workbooks() {
  local repository="$1" commit="$2" folder="$destination/${1//\//_}"
  git clone --quiet --filter=blob:none --no-checkout "https://github.com/$repository.git" "$folder"
  git -C "$folder" fetch --quiet --depth 1 origin "$commit"
  git -C "$folder" ls-tree -r --name-only "$commit" \
    | grep -iE '\.xls[xm]$|^LICENSE' \
    | xargs git -C "$folder" checkout --quiet "$commit" --
  echo "$repository: $(find "$folder" -name '*.xls[xm]' -not -path '*/.git/*' | wc -l) workbooks"
}

fetch_workbooks bradbase/xlcalculator 0a187c97f0175bdee854d47d161a61c7cb0bd699
fetch_workbooks dgorissen/pycel 45c0ce9839767f474626966744760c3980179d95
fetch_workbooks vinci1it2000/formulas 0b14f8f61fcc42b3a3d9ec97ce36e87337e3498f
