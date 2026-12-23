#!/usr/bin/env bash
set -euo pipefail

# Pack CLDR release distribution artifacts.
# Intended to be run from the CLDR repository root after production data generation.

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_ROOT="$(cd "${SCRIPT_DIR}/../.." && pwd)"

cd "${REPO_ROOT}"

rm -rfv dist
mkdir -p dist
DIST="$(pwd)/dist"

echo '::group::cldr-common.zip'
cp LICENSE ../cldr-staging/production/
bash .github/workflows/data-readme.sh > ../cldr-staging/production/README.md
(cd ../cldr-staging/production ; zip -r "${DIST}/cldr-common.zip" .)
echo '::endgroup'

echo '::group::cldr-exemplars-delta.zip'
cp LICENSE ../cldr-staging/exemplars-delta/
bash .github/workflows/data-readme.sh > ../cldr-staging/exemplars-delta/README.md
(cd ../cldr-staging/production ; zip -r "${DIST}/cldr-exemplars-delta.zip" .)
echo '::endgroup'

echo '::group::cldr-keyboards.zip'
(cd ../cldr-staging/production ; zip -r "${DIST}/cldr-keyboards.zip" LICENSE README.md keyboards)
echo '::endgroup'

cp tools/cldr-code/target/cldr-code.jar dist/cldr-tools.jar
