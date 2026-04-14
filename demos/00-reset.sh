#!/bin/bash
# Reset the lab cluster between rehearsals.
# Wipes all data, restarts, re-verifies.

set -e

echo "Stopping and wiping all volumes..."
docker compose down -v

echo "Starting fresh cluster..."
docker compose up -d

echo "Waiting for cluster to be healthy..."
sleep 3

export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

until etcdctl endpoint health 2>/dev/null | grep -q "is healthy"; do
    echo "  waiting..."
    sleep 1
done

echo ""
echo "Cluster ready:"
etcdctl endpoint status --write-out=table
