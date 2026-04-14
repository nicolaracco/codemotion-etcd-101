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


# ─── [2] The basics: put, get, watch ────────────────────────
section

# Disable job control notifications so killing the watch is silent
run 'set +m'
run 'etcdctl watch /app/ --prefix &'
run 'WATCH_PID=$!'
run 'disown'
run 'sleep 0.3'

pe 'etcdctl put /app/config "{\"port\":8080}"'
wait
pe "etcdctl get /app/config"
wait
pe "etcdctl get /app/ --prefix --keys-only"
wait
pe "etcdctl del /app/config"
wait

run '{ kill $WATCH_PID; } 2>/dev/null'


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


# ─── [4] Fill 6,000 keys (run, then go back to slides) ──────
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

section

pe "etcdctl alarm list"

section

pe 'etcdctl put /demo/key "blocked"'


# ─── [6] Compaction ≠ Defragmentation ───────────────────────
section

pe 'REV=$(etcdctl endpoint status --write-out=json | jq ".[0].Status.header.revision")'
pe 'etcdctl compact $REV'

pe 'etcdctl endpoint status --write-out=json | jq ".[] | .Status.dbSize"'
wait

pe 'etcdctl defrag'

pe 'etcdctl endpoint status --write-out=json | jq ".[] | .Status.dbSize"'
wait

pe 'etcdctl alarm disarm'

pe 'etcdctl put /test "writes work again"'

pe 'etcdctl alarm list'


# ─── [7] Benchmark and disk health ──────────────────────────
section

# Remove the 3 MB quota — etcdctl check perf needs more space
pe 'sed -i "" "/--quota-backend-bytes/d" docker-compose.yaml'
wait

pe 'cat docker-compose.yaml'
wait

pe 'docker compose up -d'
run 'sleep 3'

pe 'docker run --rm --volumes-from etcd1 quay.io/openshift-scale/etcd-perf'
wait

pe 'etcdctl check perf --load="s"'
wait

pe 'time etcdctl put /probe "x"'


# ─── [8] Losing nodes: one, then two ────────────────────────
section

pe 'etcdctl endpoint health'

pe 'docker stop etcd1'

run 'sleep 2'

pe 'etcdctl endpoint status --write-out=table'

pe 'etcdctl put /test "still working"'

pe 'docker stop etcd2'

pe 'etcdctl put /test "hello"'

pe 'docker start etcd1 etcd2'
run 'sleep 2'
pe 'etcdctl endpoint health'


# ─── [9] When a restarted node can't reconcile ──────────────
section

pe 'docker compose rm -sv etcd2'
pe 'rm -rf etcd2-data'
pe 'docker compose up -d etcd2'
run 'sleep 2'

pe 'etcdctl member list'

run 'MEMBER_ID=$(etcdctl member list | grep etcd2 | cut -d"," -f1)'

pe 'etcdctl member remove $MEMBER_ID'

pe 'etcdctl member add etcd2 --peer-urls=http://etcd2:2380'

pe 'etcdctl member list'

# etcd2 must restart with --initial-cluster-state=existing (not "new")
pe 'sed -i "" "s/--initial-cluster-state=new/--initial-cluster-state=existing/" docker-compose.yaml'
pe 'docker compose up -d etcd2'
run 'sleep 3'
pe 'etcdctl endpoint health'


# ─── [10] Snapshot: backup and restore ──────────────────────
section

pe 'etcdctl put /before-disaster "I was here"'

pe 'env -u ETCDCTL_ENDPOINTS etcdctl --endpoints=http://localhost:2379 snapshot save etcd-snap.db'

pe 'etcdutl snapshot status etcd-snap.db --write-out=table'

pe 'docker compose down -v'

pe 'etcdutl snapshot restore etcd-snap.db --data-dir=./etcd1-restored'
