#!/bin/bash
# Slide: "Watch the DB grow"
#
# Reveals the result of the 6,000-key write loop that was launched
# on slide "Getting to know our cluster".

. ./demo-magic.sh -n

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

clear

p "# Remember the loop we launched at the start?"
p "# 6,000 puts on the SAME key /demo/key."
p ""

# Check current DB size
pe "etcdctl endpoint status --write-out=json | jq '.[] | .Status.dbSize'"

p ""
p "# ~2.8 MB — for ONE key."
p ""

# Confirm it's a single key
pe "etcdctl get /demo/key --count-only"

p ""
p "# One key. 6,000 revisions retained. That's MVCC."
