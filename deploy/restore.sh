#!/bin/sh
# Refuse to overwrite an existing workspace. Start on a new host or a fresh project/volume.
set -eu
file=${1:?Supply an absolute .tgz path from backup.sh}
case "$file" in /*.tgz) ;; *) echo 'Use an absolute path ending in .tgz.' >&2; exit 2;; esac
cd "$(dirname "$0")"
compose() { docker compose --env-file .env -f compose.yaml "$@"; }
[ -z "$(compose ps --status running -q workspace)" ] || { echo 'Stop the destination workspace before restoring.' >&2; exit 1; }
tar -tzf "$file" | grep -Fx './workspace.sqlite' >/dev/null
compose create workspace >/dev/null
container=$(compose ps -a -q workspace)
[ -n "$container" ]
image=$(docker inspect --format '{{.Config.Image}}' "$container")
volume=$(docker inspect --format '{{range .Mounts}}{{if eq .Destination "/data"}}{{.Name}}{{end}}{{end}}' "$container")
[ -n "$volume" ] || { echo "Expected a named /data volume." >&2; exit 1; }
docker run --rm -i --mount "type=volume,src=$volume,dst=/data" "$image" sh -ec '
  [ -z "$(ls -A /data)" ] || { echo "Restore requires an empty data volume." >&2; exit 1; }
  stage=$(mktemp -d /data/.restore.XXXXXX)
  cleanup() { cd /data; rm -rf -- "$stage"; }
  trap cleanup EXIT
  trap "exit 1" HUP INT TERM
  tar -xz --no-same-owner -C "$stage"
  cd "$stage"
  test -s workspace.sqlite
  node --input-type=module -e "import {DatabaseSync} from \"node:sqlite\"; const db=new DatabaseSync(\"./workspace.sqlite\",{readOnly:true}); if(db.prepare(\"PRAGMA integrity_check\").get().integrity_check!==\"ok\")process.exit(1); db.close()"
  for entry in ./* ./.[!.]* ./..?*; do
    [ -e "$entry" ] || continue
    mv -- "$entry" /data/
  done
' < "$file"
echo 'Restore verified. Start the workspace after checking the destination configuration.'
