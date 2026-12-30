#!/usr/bin/env bash
# Run after bun run build on Ubuntu with Node, a JDK, curl and unzip.
# Only the generated documents and parts selected by the validators are checked.
set -euo pipefail

if [[ $# != 1 || ( $1 != xlsx && $1 != ods ) ]]; then
  echo "usage: $0 xlsx|ods" >&2
  exit 2
fi

scripts=$(cd -- "$(dirname -- "$0")" && pwd)
work=$(mktemp -d "${TMPDIR:-/tmp}/hucre-schemas.XXXXXXXX")
trap 'rm -rf -- "$work"' EXIT
trap 'exit 130' INT
trap 'exit 143' TERM
export TMPDIR="$work"

# Verify each asset before extraction or execution. Keep schema resolution
# local, including the transitive imports of OPC core properties.
export JAVA_TOOL_OPTIONS="${JAVA_TOOL_OPTIONS:-} -Djavax.xml.accessExternalSchema=file -Djavax.xml.accessExternalDTD=file"
fetch() {
  local url=$1 checksum=$2 path=$3
  curl --proto '=https' --fail --silent --show-error --location \
    --retry 3 --connect-timeout 15 --max-time 120 --output "$path" "$url"
  printf '%s  %s\n' "$checksum" "$path" | sha256sum --check
}

inventory() {
  if [[ -n ${INVENTORY_DIR:-} ]]; then
    mkdir -p "$INVENTORY_DIR"
    node "$scripts/spec-coverage.mjs" "--$1" "$2" --inventory "$INVENTORY_DIR/$1.json" --out "$work/$1.md"
  fi
}

if [[ $1 == xlsx ]]; then
  # ECMA-376 fifth edition, Transitional and Open Packaging Conventions.
  ecma=https://ecma-international.org/wp-content/uploads
  fetch "$ecma/ECMA-376-4_5th_edition_december_2016.zip" \
    bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd "$work/part4.zip"
  fetch "$ecma/ECMA-376-2_5th_edition_december_2021.zip" \
    1d489dc491168ea1f9e9a59063acc8dd5f02b4ad1d21aa7ec19ba9a58d020c70 "$work/part2.zip"
  unzip -p "$work/part4.zip" OfficeOpenXML-XMLSchema-Transitional.zip > "$work/xsd.zip"
  unzip -p "$work/part2.zip" OpenPackagingConventions-XMLSchema.zip > "$work/opc.zip"
  unzip -q "$work/xsd.zip" -d "$work/xsd"
  opc="$work/opc"
  unzip -q "$work/opc.zip" -d "$opc"

  dc=https://www.dublincore.org/schemas/xmls/qdc/2003/04/02
  fetch "$dc/dc.xsd" \
    bc1d454db1bb20dfb1867a3fe0cf007775fc4afa33a5df425c12d854f049f1f6 "$opc/dc.xsd"
  fetch "$dc/dcterms.xsd" \
    6328c8b574c166f8ebc28d07231e6ee47121e9791689b70c3afa665f22099fed "$opc/dcterms.xsd"
  fetch "$dc/dcmitype.xsd" \
    4980845d0bedcf45e707fa64eb47492ae4f95ac4ae42f5c3c68b58c0bc9e8e49 "$opc/dcmitype.xsd"
  w3c=https://www.w3.org/2001/03
  fetch "$w3c/xml.xsd" \
    0ed94db44402526e7a683424d0bd4b65e5bc50e65d9b9a762b11b30bae06d0c8 "$opc/xml.xsd"
  fetch "$w3c/XMLSchema.dtd" \
    c69f01c9bc174fef53908e322e8e294b1f54f9f3430242b02ad8237322eae4b1 "$opc/XMLSchema.dtd"
  fetch "$w3c/datatypes.dtd" \
    6946432ca7af2e9584f91b48564111fd2c73c8debbbcd9a0e3f5ddd382eeb51c "$opc/datatypes.dtd"
  # Redirect schema locations only. Namespace identifiers must stay unchanged.
  sed -i 's|schemaLocation="http://dublincore.org/schemas/xmls/qdc/2003/04/02/|schemaLocation="|g' \
    "$opc/opc-coreProperties.xsd"
  sed -i 's|schemaLocation="http://www.w3.org/2001/03/xml.xsd"|schemaLocation="xml.xsd"|g' \
    "$opc/dc.xsd" "$opc/dcterms.xsd"

  inventory sml "$work/xsd/sml.xsd"
  node "$scripts/validate-ooxml.mjs" --schema "$work/xsd/sml.xsd" --opc "$opc"
else
  # OASIS OpenDocument 1.3, including the separate manifest grammar.
  oasis=https://docs.oasis-open.org/office/OpenDocument/v1.3/os/schemas
  fetch "$oasis/OpenDocument-v1.3-schema.rng" \
    40bad03efdbb02825230d357da0aa6ac679934c5bf56c6281752c0c24d58e4e6 "$work/document.rng"
  fetch "$oasis/OpenDocument-v1.3-manifest-schema.rng" \
    8aee71f03484be112af972d622cc9031280c007b0a454ae8815e8e333c9bdd17 "$work/manifest.rng"
  fetch https://repo.maven.apache.org/maven2/org/relaxng/jing/20220510/jing-20220510.jar \
    a60eb8a56d523bce08d07b08229dde9bab1f6b07b4b9eaa853c6fe8490a76d8c "$work/jing.jar"

  inventory odf "$work/document.rng"
  node "$scripts/validate-odf.mjs" --schema "$work/document.rng" \
    --manifest-schema "$work/manifest.rng" --jing "$work/jing.jar"
fi
