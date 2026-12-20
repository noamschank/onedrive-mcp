#!/bin/sh
# Runs as root only long enough to give the volume to the unprivileged "app" user, then drops all
# privileges for good (no new privileges, no supplementary groups) and starts the connector.
set -eu
mkdir -p /data
chown -R app:app /data
chmod 700 /data
exec setpriv --reuid=app --regid=app --clear-groups --no-new-privs --inh-caps=-all --bounding-set=-all \
  python /app/main.py
