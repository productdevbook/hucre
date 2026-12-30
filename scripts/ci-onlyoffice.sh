#!/usr/bin/env bash
# Run after bun run build on an Ubuntu x64 runner with Node 24.
# Locally, X2T=/path/to/converter/x2t skips the download.
set -euo pipefail

if [[ ! -s dist/index.mjs ]]; then
  echo "Missing dist/index.mjs. Run bun run build first." >&2
  exit 1
fi

work=$(mktemp -d "${RUNNER_TEMP:-${TMPDIR:-/tmp}}/hucre-onlyoffice.XXXXXXXX")
trap 'rm -rf -- "$work"' EXIT
export TMPDIR="$work"

if [[ -z ${X2T:-} ]]; then
  # Pin the asset and its digest together. Verify before unpacking.
  # https://api.github.com/repos/ONLYOFFICE/DesktopEditors/releases/tags/v10.0.0
  url=https://github.com/ONLYOFFICE/DesktopEditors/releases/download/v10.0.0/onlyoffice-desktopeditors_amd64.deb
  sha256=2190edb4022a2ac2f6eee0f78815520f0e4ece1e8a1097c645a6f9b225c8b59c
  package="$work/editors.deb"
  curl --fail --silent --show-error --location --retry 3 --proto '=https' --output "$package" "$url"
  printf '%s  %s\n' "$sha256" "$package" | sha256sum --check -
  dpkg-deb --extract "$package" "$work/root"
  rm -- "$package"
  X2T="$work/root/opt/onlyoffice/desktopeditors/converter/x2t"
fi

# Load the bundled libraries only in the converter process. Each test
# invokes x2t with an input and a new output path, including Editor.bin.
export HUCRE_X2T
HUCRE_X2T=$(command -v -- "$X2T") || {
  echo "Cannot find x2t at $X2T" >&2
  exit 1
}
if [[ ! -f $HUCRE_X2T || ! -x $HUCRE_X2T ]]; then
  echo "Cannot execute $HUCRE_X2T" >&2
  exit 1
fi
export X2T="$work/convert"
cat > "$X2T" <<'CONVERT'
#!/usr/bin/env bash
set -euo pipefail
dir=$(dirname -- "$HUCRE_X2T")
export LD_LIBRARY_PATH="$dir:$dir/..${LD_LIBRARY_PATH:+:$LD_LIBRARY_PATH}"
"$HUCRE_X2T" "$@"
if [[ ! -s $2 ]]; then
  echo "ONLYOFFICE did not produce $2" >&2
  exit 1
fi
CONVERT
chmod +x "$X2T"

node scripts/onlyoffice.mjs
node scripts/office-roundtrip.mjs onlyoffice
