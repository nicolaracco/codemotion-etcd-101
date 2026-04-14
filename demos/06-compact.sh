#!/bin/bash
# Slide: "Compaction ≠ Defragmentation"
#
# Recovery from the NOSPACE alarm:
#   1. compact to the current revision
#   2. defrag (reclaims disk)
#   3. alarm disarm (re-enables writes)

. ./demo-magic.sh -n

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

clear

# 1. Compact up to the current revision
pe 'REV=$(etcdctl endpoint status --write-out=json | jq ".[0].Status.header.revision")'
pe 'etcdctl compact $REV'

p ""
p "# Compaction removed old revisions logically..."
p "# ...but the db file is still ~3 MB:"
p ""

pe 'etcdctl endpoint status --write-out=json | jq ".[] | .Status.dbSize"'

p ""
p "# 2. Defrag — rewrites the file, reclaims disk"
p ""

pe 'etcdctl defrag'

pe 'etcdctl endpoint status --write-out=json | jq ".[] | .Status.dbSize"'

p ""
p "# ~20 KB. 3 MB → 20 KB."
p ""
p "# 3. Disarm the NOSPACE alarm to re-enable writes"
p ""

pe 'etcdctl alarm disarm'

# Confirm writes work again
pe 'etcdctl put /test "writes work again"'

pe 'etcdctl alarm list'

p ""
p "# No alarms. Cluster back to normal."
