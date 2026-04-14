#!/bin/bash
# Slide: "Real scenario: the 2 GB limit"
#
# The lab cluster was started with --quota-backend-bytes=3145728 (3 MB).
# The previous demo left us at ~2.8 MB. Continue the write loop —
# it will hit the quota partway through.

. ./demo-magic.sh -n

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

clear

p "# quota: 3 MB — DB currently at ~2.8 MB"
p "# VALUE is still set from the previous demo. Keep writing..."
p ""

pe 'for i in $(seq 6001 8000); do etcdctl put /demo/key "${VALUE}-${i}"; done'

p ""
p "# Error: mvcc: database space exceeded"
p ""

# Show the alarm
pe "etcdctl alarm list"

p ""
p "# NOSPACE alarm is set. The cluster is now read-only."
p ""

# Prove writes are blocked
pe 'etcdctl put /demo/key "blocked"'

p ""
p "# Writes rejected. Time to recover — next slide."
