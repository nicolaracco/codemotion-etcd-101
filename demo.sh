#!/bin/bash
# ═══════════════════════════════════════════════════════════
#  etcd101 — single demo script for the talk
#
#  Usage:
#    ./demo.sh
#
#  Flow:
#    - Press ENTER to advance each command (demo-magic simulates typing).
#    - Press ENTER on `wait` points to pause for explanation.
# ═══════════════════════════════════════════════════════════

_SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

# ─── Preparatory cleanup (silent, runs before the demo starts) ───
echo "Preparing clean lab environment..."
(
    cd "${_SCRIPT_DIR}/llab"
    # Reset docker-compose.yaml to the with-quota baseline (3 MB)
    cp docker-compose.0.yaml docker-compose.yaml
    docker compose down -v > /dev/null 2>&1
    rm -rf etcd?-data etcd?-restored etcd-snap.db 2>/dev/null
) || true
echo "Ready."
sleep 1

. "${_SCRIPT_DIR}/demo-magic.sh" -n

# Syntax-highlighted cat using pygmentize from the local uv env
cat() {
    if [ -f "$1" ]; then
        command uv run --project "${_SCRIPT_DIR}" pygmentize -O style=monokai -l yaml "$1" 2>/dev/null \
            || command cat "$1"
    else
        command cat "$@"
    fi
}

# Section separator — just a quiet pause between demo blocks
section() {
    echo ""
    wait
}

# Silently execute a command (demo-magic's `cmd` is interactive — don't use it).
run() {
    eval "$@"
}


# ─── [0] Lab setup ──────────────────────────────────────────
section

pe "cd llab"

pe "cat docker-compose.yaml"

wait

pe "docker compose up -d"

run 'sleep 2'

pe 'export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383'

pe "etcdctl endpoint health"


# ─── [1] Getting to know our cluster ────────────────────────
section

pe "etcdctl endpoint status --write-out=table"

wait

pe "etcdctl endpoint status --write-out=json | jq"


# ─── [2] The basics: put, get ──────────────────────────────
section

pe 'etcdctl put /app/config "{\"port\":8080}"'
wait
pe "etcdctl get /app/config"
wait
pe "etcdctl get /app/ --prefix --keys-only"
wait
pe "etcdctl del /app/config"


# ─── [3] Leases: TTL-based key expiration ───────────────────
section

# First show the raw output so the audience sees the lease ID format
pe 'etcdctl lease grant 10'
wait

# Now capture it into a variable
run 'LEASE_ID=$(etcdctl lease grant 10 | grep -oE "[0-9a-f]{16}" | head -1)'
pe 'etcdctl put /service/web1 "alive" --lease=$LEASE_ID'

pe 'etcdctl get /service/web1'

echo "# waiting 11 seconds for the lease to expire..."
run 'sleep 11'

pe 'etcdctl get /service/web1'


# ─── [4] Fill 6,000 keys (then go back to slides) ──────────
section

pe 'VALUE=$(head -c 256 /dev/urandom | base64)'

# Type the loop, wait for speaker to explain it, then execute
p 'for i in $(seq 1 6000); do etcdctl put /demo/key "${VALUE}-${i}"; done'
wait
run 'for i in $(seq 1 6000); do etcdctl put /demo/key "${VALUE}-${i}"; done'


# ─── [4b] Watch the DB grow (after returning from slides) ───
section

pe "etcdctl endpoint status --write-out=json | jq '.[] | .Status.dbSize'"

pe "etcdctl get /demo/key --write-out=fields --count-only"


# ─── [5] Real scenario: the 2 GB limit ──────────────────────
section

pe 'for i in $(seq 6001 7000); do etcdctl put /demo/key "${VALUE}-${i}"; done'

pe 'etcdctl endpoint status --write-out=json | jq'
wait

pe "etcdctl alarm list"

section

pe 'etcdctl put /demo/key "blocked"'


# ─── [6] Compaction ≠ Defragmentation ───────────────────────
section

pe 'REV=$(etcdctl endpoint status --write-out=json | jq ".[0].Status.header.revision")'

# Show the compact command, pause to explain, then execute
p 'etcdctl compact $REV'
wait
run 'etcdctl compact $REV'

pe 'etcdctl endpoint status --write-out=json | jq ".[] | .Status.dbSize"'
wait

p 'etcdctl defrag'
wait
run 'etcdctl defrag'

pe 'etcdctl endpoint status --write-out=json | jq ".[] | .Status.dbSize"'
wait

pe 'etcdctl alarm disarm'

pe 'etcdctl put /test "writes work again"'

pe 'etcdctl alarm list'


# ─── [7] Losing nodes: one, then two ────────────────────────
section

# Show current state before killing — note the revision
pe 'etcdctl endpoint status --write-out=table'
wait

pe 'docker stop etcd1'

run 'sleep 2'

pe 'etcdctl endpoint status --write-out=table'

pe 'etcdctl put /test "still working"'
wait

pe 'docker stop etcd2'

pe 'etcdctl put /test "hello"'
wait

pe 'docker start etcd1 etcd2'
run 'sleep 2'
# Show status — etcd2 has recovered the missing revision
pe 'etcdctl endpoint status --write-out=table'


# ─── [9] When a restarted node can't reconcile ──────────────
section

pe 'docker compose rm -sv etcd2'
pe 'rm -rf etcd2-data'
pe 'docker compose up -d etcd2'
run 'sleep 2'

# Show that etcd2 crashed — it can't reconcile with empty data dir
pe 'docker compose logs etcd2 --tail 20'
wait

pe 'docker compose ps'
wait

pe 'etcdctl member list'
wait

run 'MEMBER_ID=$(etcdctl member list | grep etcd2 | cut -d"," -f1)'

pe 'etcdctl member remove $MEMBER_ID'
wait

pe 'etcdctl member add etcd2 --peer-urls=http://etcd2:2380'
wait

pe 'etcdctl member list'

# etcd2 must restart with --initial-cluster-state=existing (not "new")
pe 'sed -i "" "s/--initial-cluster-state=new/--initial-cluster-state=existing/" docker-compose.yaml'
wait

# Show how the compose file changed
pe 'cat docker-compose.yaml'
wait

pe 'docker compose up -d etcd2'
run 'sleep 3'
pe 'etcdctl endpoint health'


# ─── [10] Snapshot: backup and restore ──────────────────────
section

pe 'etcdctl put /before-disaster "I was here"'
wait

pe 'env -u ETCDCTL_ENDPOINTS etcdctl --endpoints=http://localhost:2379 snapshot save etcd-snap.db'
wait

pe 'etcdutl snapshot status etcd-snap.db --write-out=table'
wait

# Simulate disaster: stop everything, wipe all data directories
pe 'docker compose down -v'
pe 'rm -rf etcd1-data etcd2-data etcd3-data'
wait

# Restore the snapshot into EACH data directory
pe 'etcdutl snapshot restore etcd-snap.db --data-dir=./etcd1-data'
pe 'etcdutl snapshot restore etcd-snap.db --data-dir=./etcd2-data'
pe 'etcdutl snapshot restore etcd-snap.db --data-dir=./etcd3-data'
wait

# Restart the cluster
pe 'docker compose up -d'
run 'sleep 3'

# Verify recovery
pe 'etcdctl endpoint health'

pe 'etcdctl get /before-disaster'
wait
