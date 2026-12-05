#!/bin/sh
# Take a consistent copy of both SQLite and published shares during a short maintenance window.
set -eu
umask 077
file=${1:?Supply a new absolute .tgz path on the backup disk}
case "$file" in /*.tgz) ;; *) echo 'Use an absolute path ending in .tgz.' >&2; exit 2;; esac
[ ! -e "$file" ] || { echo 'The destination already exists.' >&2; exit 1; }
cd "$(dirname "$0")"
compose() { docker compose --env-file .env -f compose.yaml "$@"; }
container=$(compose ps --status running -q workspace)
[ -n "$container" ] || { echo 'Start the source workspace before backing it up.' >&2; exit 1; }
image=$(docker inspect --format '{{.Config.Image}}' "$container")
volume=$(docker inspect --format '{{range .Mounts}}{{if eq .Destination "/data"}}{{.Name}}{{end}}{{end}}' "$container")
[ -n "$volume" ] || { echo "Expected a named /data volume." >&2; exit 1; }
stage=$(mktemp "$file.XXXXXX")
cleanup() { rm -f "$stage"; compose start workspace >/dev/null; }
trap cleanup EXIT
trap 'exit 1' HUP INT TERM
compose stop workspace >/dev/null
docker run --rm --mount "type=volume,src=$volume,dst=/data,readonly" "$image" tar -C /data -czf - . > "$stage"
tar -tzf "$stage" | grep -Fx './workspace.sqlite' >/dev/null
# Link an existing inode so an intervening backup cannot be overwritten.
ln "$stage" "$file"
echo "Backup written to $file"
