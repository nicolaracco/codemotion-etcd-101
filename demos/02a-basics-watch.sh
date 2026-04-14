#!/bin/bash
# Slide: "The basics: put, get, watch" — TERMINAL 1
#
# Demonstrates put, get, prefix get, delete, then opens a watch.
# The watch blocks — switch to TERMINAL 2 to trigger events.

. ./demo-magic.sh -n

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

clear

# PUT — write a key
pe 'etcdctl put /app/config "{\"port\":8080}"'

# GET — read it back
pe "etcdctl get /app/config"

# GET with prefix — list a subtree
pe "etcdctl get /app/ --prefix --keys-only"

# DELETE
pe "etcdctl del /app/config"

p ""
p "# Now — WATCH (this will block; switch to terminal 2)"
p ""

pe "etcdctl watch /app/ --prefix"
