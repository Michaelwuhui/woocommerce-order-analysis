#!/bin/sh
set -eu
# Run on the approved host, with the migration owner's PGSERVICE already configured.
: "${PGSERVICE:?set the approved service alias first}"
cd "$(dirname "$0")"
systemctl disable --now woo-cz02-1a.timer
systemctl stop woo-cz02-1a.service
psql -X -v ON_ERROR_STOP=1 -f rollback.sql
printf '%s\n' 'CZ02 intake disabled. Imported rows reverted. History protection retained.'
