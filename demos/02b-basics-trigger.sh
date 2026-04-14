#!/bin/bash
# Slide: "The basics: put, get, watch" — TERMINAL 2
#
# Runs in parallel with the watch in terminal 1.
# Watch events appear in real time in terminal 1.

. ./demo-magic.sh -n

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

pe 'etcdctl put /app/config "{\"port\":9090}"'
pe 'etcdctl put /app/new "hello"'
pe "etcdctl del /app/config"
