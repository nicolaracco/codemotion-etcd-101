#!/usr/bin/env bash
set -a
source "$(dirname "$0")/.env"
set +a

VALUE=$(head -c 256 /dev/urandom | base64)
for i in $(seq 1 6000); do
  etcdctl put /demo/key "${VALUE}-${i}"
done
