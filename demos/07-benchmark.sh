#!/bin/bash
# Slide: "Benchmark and disk health"
#
# Three tools:
#   1. etcd-perf — purpose-built WAL fsync benchmark
#   2. etcdctl check perf — built-in throughput + tail latency
#   3. time etcdctl put — quick per-cluster fsync probe

. ./demo-magic.sh -n

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

clear

p "# 1. etcd-perf — the gold-standard WAL fsync benchmark"
p ""

pe 'docker run --rm --volumes-from etcd1 quay.io/openshift-scale/etcd-perf'

p ""
p "# Shows p99 fsync latency — the number that really matters."
p ""

p "# 2. etcdctl check perf — built-in, tests against a live cluster"
p ""

pe 'etcdctl check perf --load="s"'

p ""
p "# 3. Quick fsync probe — run on any live cluster"
p ""

pe 'time etcdctl put /probe "x"'

p ""
p "# Under 10ms = healthy. Over 100ms = leader at risk."
