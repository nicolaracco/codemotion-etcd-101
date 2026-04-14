#!/bin/bash
# Slide: "When a restarted node can't reconcile"
#
# Simulate etcd2 losing its data directory, then recover it via
# member remove + member add + restart as a fresh member.

. ./demo-magic.sh -n

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

clear

p "# Setup: wipe etcd2's data dir to simulate corruption"
p ""

pe 'docker compose rm -sv etcd2'
pe 'docker compose up -d etcd2'

cmd 'sleep 2'

p ""
p "# member list shows config, not process health:"
p "# etcd2 still shows as 'started' even though it's broken."
p ""

pe 'etcdctl --endpoints=http://localhost:2379 member list'

p ""
p "# Copy etcd2's member ID, then:"
p ""

# Extract the id programmatically for the live demo
cmd 'MEMBER_ID=$(etcdctl --endpoints=http://localhost:2379 member list | grep etcd2 | cut -d"," -f1)'

# 1. Remove the dead member
pe 'etcdctl --endpoints=http://localhost:2379 member remove $MEMBER_ID'

# 2. Re-add as a fresh member
pe 'etcdctl --endpoints=http://localhost:2379 member add etcd2 --peer-urls=http://etcd2:2380'

p ""
p "# Now etcd2 shows as 'unstarted' until it joins:"
p ""

pe 'etcdctl --endpoints=http://localhost:2379 member list'

p ""
p "# Restart etcd2. It must use --initial-cluster-state=existing."
p "# (Pre-configured in docker-compose.yaml for the demo.)"
p ""

pe 'docker compose restart etcd2'

cmd 'sleep 3'

pe 'etcdctl endpoint health'

p ""
p "# Node rejoined. Cluster healthy."
