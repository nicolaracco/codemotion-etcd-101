#!/bin/bash
# Slide: "Losing nodes: one, then two"
#
# Two-phase demo:
#   Phase 1: kill the leader → cluster elects a new one, writes resume
#   Phase 2: kill a second node → no quorum, writes fail
#   Restore both at the end.

. ./demo-magic.sh -n

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

clear

p "# Phase 1 — lose one node"
p ""

pe 'etcdctl endpoint health'

pe 'docker stop etcd1'

p ""
p "# Wait ~1s for the election..."
p ""
cmd 'sleep 2'

pe 'etcdctl endpoint status --write-out=table'

p ""
p "# Raft term incremented. New leader elected. Writes work:"
p ""

pe 'etcdctl put /test "still working"'

p ""
p "# Phase 2 — lose a second node"
p ""

pe 'docker stop etcd2'

pe 'etcdctl put /test "hello"'

p ""
p "# Error: request timed out. No quorum."
p ""

p "# Restore both nodes:"
pe 'docker start etcd1 etcd2'

cmd 'sleep 2'

pe 'etcdctl endpoint health'

p ""
p "# Quorum restored. Cluster back to normal."
