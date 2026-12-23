#!/usr/bin/env bash
set -euo pipefail

# Generate CLDR production data and exemplars-delta.
# Intended to be run from the CLDR repository root.

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_ROOT="$(cd "${SCRIPT_DIR}/../.." && pwd)"
CLDR_DIR="${CLDR_DIR:-${REPO_ROOT}}"
MVN_SETTINGS="${MVN_SETTINGS:-${REPO_ROOT}/.github/workflows/mvn-settings.xml}"
SUMMARY_FILE="${GITHUB_STEP_SUMMARY:-/dev/null}"

cd "${REPO_ROOT}"

cldr-tool() {
  local mainClass="$1"
  shift
  local arg="${1:-}"
  if [[ "" == "$(echo "${mainClass}" | tr -c -d .)" ]]; then
    # no package given - use default package
    mainClass="org.unicode.cldr.tool.${mainClass}"
  fi
  echo "- :gear: Running ${mainClass} ${arg}" >> "${SUMMARY_FILE}"
  echo "::group::${mainClass} ${arg}"
  mvn -s "${MVN_SETTINGS}" -B "-DCLDR_DIR=${CLDR_DIR}" --file=tools/pom.xml -pl cldr-code ${JVM_OPTS:-} exec:java -Dexec.mainClass="${mainClass}" "-Dexec.args=${arg}"
  echo "::endgroup::"
}

## OK, now run the actual tools
mkdir -vp ../cldr-archive
cldr-tool GenerateProductionData
cldr-tool GenerateProductionData '-x true -k true -d../cldr-staging/exemplars-delta/common --delta=../cldr-staging/production/common'
