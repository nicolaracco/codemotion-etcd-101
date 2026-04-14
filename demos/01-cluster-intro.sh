#!/bin/bash
# Slide: "Getting to know our cluster"
#
# What it does:
#   1. Shows the cluster endpoint status table (leader, raft term, db size)
#   2. Launches the 6,000-key write loop in the background
#      — this runs during the theory slides so "Watch the DB grow"
#      reveals the result later.

. ./demo-magic.sh -n

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

clear

# 1. Show the cluster in a single command
pe "etcdctl endpoint status --write-out=table"

p ""
p "# Now we launch the background write loop."
p "# It will run while we cover the theory slides."
p ""

pe 'VALUE=$(head -c 256 /dev/urandom | base64)'
pe 'for i in $(seq 1 6000); do etcdctl put /demo/key "${VALUE}-${i}" > /dev/null; done &'

p ""
p "# Loop running in background (PID: $!)"
p "# We'll check the result after Section 1."
