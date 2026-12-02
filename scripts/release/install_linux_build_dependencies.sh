#!/usr/bin/env bash
# Production builds use the workflow's immutable Ubuntu image and this archive snapshot.
set -euo pipefail
export LC_ALL=C

if [[ "$(id -u)" != 0 || ! -f /.dockerenv ]]; then
  echo 'Linux release dependencies must be installed inside the release container.' >&2
  exit 2
fi

source /etc/os-release
if [[ "$ID" != ubuntu || "$VERSION_ID" != 24.04 || "$(dpkg --print-architecture)" != amd64 ]]; then
  echo 'Linux release dependencies require Ubuntu 24.04 amd64.' >&2
  exit 2
fi

work=$(mktemp -d /tmp/docwen-release-apt.XXXXXXXX)
trap 'rm -rf -- "$work"' EXIT
chmod 0755 "$work"
sources="$work/frozen.sources"
snapshot=20260909T000000Z
archive_uri=https://snapshot.ubuntu.com/ubuntu/$snapshot/
# The release dependency plan uses only main and universe.
cat > "$sources" <<SOURCES
Types: deb
URIs: $archive_uri
Suites: noble noble-updates noble-security
Components: main universe
Signed-By: /usr/share/keyrings/ubuntu-archive-keyring.gpg
SOURCES

packages=(binutils xvfb xauth libegl1 libgl1 libxkbcommon-x11-0 libxcb-cursor0
  libglib2.0-0t64 libfontconfig1 libnss3 libdbus-1-3 libgcrypt20 fonts-dejavu-core)
cache_root=${DOCWEN_RELEASE_APT_CACHE_DIR:-}
index_prefix=snapshot.ubuntu.com_ubuntu_${snapshot}_dists_
# Bind restored metadata to this exact snapshot as well as Ubuntu's signature.
suites=(noble noble-updates noble-security)
release_hashes=(
  cdb2f31d809f589719a53c6ad15f255b27569c4059542ada282aaa21b8e164b0
  6698bd464397e9d49eddbc978c926c63e0b23aa3f196345e1aebe93b891f24b1
  93f873c46f0eac6e14e84db35092a38da68cafed6d6bfc0c7cbc959be1013707
)
shopt -s nullglob

configure_state() {
  state=$1
  install -d -m 0755 "$state/lists" "$state/archives"
  install -d -m 0700 -o _apt -g root "$state/lists/partial" "$state/archives/partial"
  # Ignore all image repositories and previously generated APT caches.
  apt_options=(-o "Dir::Etc::sourcelist=$sources" -o 'Dir::Etc::sourceparts=-'
    -o "Dir::State::lists=$state/lists" -o "Dir::Cache::archives=$state/archives"
    -o 'Dir::Cache::pkgcache=' -o 'Dir::Cache::srcpkgcache='
    -o 'Acquire::Retries=3' -o 'Acquire::http::Timeout=30' -o 'Acquire::https::Timeout=30'
    -o 'APT::Keep-Downloaded-Packages=true' -o 'Binary::apt-get::APT::Keep-Downloaded-Packages=true')
}

verify_metadata() {
  local i suite inrelease component expected actual issued expires now
  local -a indexes
  now=$(date -u +%s) || return 1
  for i in "${!suites[@]}"; do
    suite=${suites[i]}
    inrelease="$state/lists/$index_prefix${suite}_InRelease"
    [[ -f "$inrelease" && ! -L "$inrelease" ]] || return 1
    printf '%s  %s\n' "${release_hashes[i]}" "$inrelease" | sha256sum --check --quiet || return 1
    gpgv --keyring /usr/share/keyrings/ubuntu-archive-keyring.gpg "$inrelease" || return 1
    # Apply APT's default date checks when restored metadata skips apt-get update.
    issued=$(sed -n 's/^Date: //p' "$inrelease") || return 1
    [[ -n "$issued" ]] || return 1
    issued=$(date -u -d "$issued" +%s) || return 1
    ((issued <= now + 10)) || return 1
    expires=$(sed -n 's/^Valid-Until: //p' "$inrelease") || return 1
    if [[ -n "$expires" ]]; then
      expires=$(date -u -d "$expires" +%s) || return 1
      ((now <= expires)) || return 1
    fi
    for component in main universe; do
      indexes=("$state/lists/$index_prefix${suite}_${component}_binary-amd64_Packages"*)
      [[ ${#indexes[@]} == 1 && -f "${indexes[0]}" && ! -L "${indexes[0]}" ]] || return 1
      expected=$(awk -v item="$component/binary-amd64/Packages" \
        '$0=="SHA256:" {active=1;next} active && $0!~/^ / {active=0} active && $3==item {print $1}' "$inrelease") || return 1
      [[ "$expected" =~ ^[a-f0-9]{64}$ ]] || return 1
      actual=$(/usr/lib/apt/apt-helper cat-file "${indexes[0]}" | sha256sum | cut -d ' ' -f 1) || return 1
      [[ "$actual" == "$expected" ]] || return 1
    done
  done
}

plan_archives() {
  mkdir -p "$work/plan-archives" || return 1
  # Ask the same APT solver for every required archive, including files already
  # present in our real archive directory. The indexes were authenticated above.
  timeout --signal=TERM --kill-after=10s 1m apt-get "${apt_options[@]}" -o "Dir::Cache::archives=$work/plan-archives" \
    -o 'Acquire::ForceHash=SHA256' --print-uris --download-only install -y --no-install-recommends \
    "${packages[@]}" >"$work/archive-plan" || return 1
}

verify_archives() {
  local archive uri name size checksum extra count=0
  local -a archives=("$state/archives/"*.deb)
  local -A planned=()
  plan_archives || return 1
  while read -r uri name size checksum extra; do
    [[ "$uri" == \'* ]] || continue
    [[ "$uri" == \'"$archive_uri"*\' &&
      "$name" =~ ^[a-zA-Z0-9][a-zA-Z0-9.+%_~:-]+\.deb$ &&
      "$size" =~ ^[1-9][0-9]*$ && "$checksum" =~ ^SHA256:[a-fA-F0-9]{64}$ &&
      -z "$extra" && -z ${planned[$name]:-} ]] || return 1
    planned[$name]=1
    archive="$state/archives/$name"
    [[ -f "$archive" && ! -L "$archive" ]] || return 1
    [[ "$(stat -c %s -- "$archive")" == "$size" ]] || return 1
    printf '%s  %s\n' "${checksum#SHA256:}" "$archive" | sha256sum --check --quiet || return 1
    count=$((count + 1))
  done <"$work/archive-plan"
  ((count > 0 && count == ${#archives[@]})) || return 1
  printf 'Verified %s dependency archives against the signed APT plan\n' "$count"
}

recover_snapshot_archives() {
  # A failed snapshot download may leave complete, authenticated packages. Keep
  # them, and request only missing or corrupt bytes from Ubuntu's official pool.
  verify_metadata && plan_archives &&
    timeout --signal=TERM --kill-after=10s 5m uv run --no-project python \
      scripts/release/fetch_linux_archives.py --plan "$work/archive-plan" \
      --snapshot-uri "$archive_uri" --archives-dir "$state/archives" &&
    verify_archives
}

fetch_with_retry() {
  local label=$1 budget=$2 attempt status
  shift 2
  for attempt in 1 2 3 4; do
    local -a archives=("$state/archives/"*.deb)
    printf 'APT %s attempt %s with %s complete archives\n' "$label" "$attempt" "${#archives[@]}"
    # APT can repeat the same delayed-item warning continuously during an outage.
    if timeout --signal=TERM --kill-after=10s "$budget" apt-get "${apt_options[@]}" "$@" 2>&1 |
      awk '/^W: Tried to start delayed item / && seen[$0]++ {next} {print; fflush()}'; then
      return 0
    else
      status=$?
    fi
    printf 'APT %s attempt %s failed with exit %s\n' "$label" "$attempt" "$status" >&2
    if [[ "$label" == archives ]] && recover_snapshot_archives; then
      return 0
    fi
    if ((attempt < 4)); then sleep "$((attempt * 30))"; fi
  done
  return "$status"
}

if [[ -n "$cache_root" && -d "$cache_root" ]]; then
  configure_state "$cache_root"
fi
if [[ -n ${state:-} ]] && verify_metadata && verify_archives; then
  echo 'Using the authenticated Ubuntu dependency cache.'
else
  configure_state "$work/apt"
  fetch_with_retry indexes 5m -o 'APT::Update::Error-Mode=any' update
  verify_metadata
  # Preserve completed downloads in this APT archive directory between attempts.
  fetch_with_retry archives 12m --download-only install -y --no-install-recommends "${packages[@]}"
  verify_archives
fi

if [[ -n "$cache_root" && "$state" != "$cache_root" ]]; then
  if ! { install -d -m 0755 "$cache_root/lists" "$cache_root/archives" &&
         cp "$state/lists/"*InRelease "$state/lists/"*Packages* "$cache_root/lists/" &&
         cp "$state/archives/"*.deb "$cache_root/archives/"; }; then
    echo 'Could not stage the optional Ubuntu dependency cache.' >&2
  fi
fi

DEBIAN_FRONTEND=noninteractive timeout --signal=TERM --kill-after=15s 15m \
  apt-get "${apt_options[@]}" --no-download install -y --no-install-recommends "${packages[@]}"

# Retain the resolved package versions in the immutable workflow log.
dpkg-query -W -f='${binary:Package}\t${Version}\n' | LC_ALL=C sort
