#!/bin/bash
# Slide: "Snapshot: backup and restore"
#
# Save a snapshot, inspect it, simulate disaster (wipe volumes),
# restore to a fresh etcd from the snapshot.

. ./demo-magic.sh -n

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

clear

# Put something identifiable so we can verify after restore
pe 'etcdctl put /before-disaster "I was here"'

p ""
p "# 1. BACKUP — snapshot save needs a SINGLE endpoint"
p ""

pe 'etcdctl --endpoints=http://localhost:2379 snapshot save etcd-snap.db'

p ""
p "# 2. Inspect the snapshot (status/restore moved to etcdutl in 3.6)"
p ""

pe 'etcdutl snapshot status etcd-snap.db --write-out=table'

p ""
p "# 3. SIMULATE DISASTER — wipe everything"
p ""

pe 'docker compose down -v'

p ""
p "# 4. RESTORE the snapshot to a fresh data dir"
p ""

pe 'etcdutl snapshot restore etcd-snap.db --data-dir=./etcd1-restored'

p ""
p "# WARNING (what this means):"
p "#   - New cluster ID generated"
p "#   - All members must be restored from the SAME snapshot"
p "#   - Any writes after the snapshot point are gone"
p ""

p "# (In production you'd bring the cluster back up pointing at the restored dir)"
