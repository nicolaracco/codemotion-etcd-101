#!/bin/bash
# Slide: "Leases: TTL-based key expiration"
#
# Grant a 10-second lease, attach a key, wait for expiry, confirm key vanished.

. ./demo-magic.sh -n

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

clear

# Grant a 10-second lease (ID captured into LEASE_ID)
pe "etcdctl lease grant 10"

p ""
p "# Copy the lease ID from above, then paste it below."
p "# (For demo, we'll capture it programmatically.)"
p ""

# Capture lease id for the next command
cmd 'LEASE_ID=$(etcdctl lease grant 10 | awk "{print \$2}")'

# Attach a key
pe 'etcdctl put /service/web1 "alive" --lease=$LEASE_ID'

# Verify it exists
pe 'etcdctl get /service/web1'

p ""
p "# Wait 11 seconds for the lease to expire..."
p ""
cmd 'sleep 11'

# Confirm the key is gone
pe 'etcdctl get /service/web1'

p ""
p "# (empty) — the lease expired, the key was auto-deleted"
