#!/usr/bin/env bash
set -a
source "$(dirname "$0")/.env"
set +a

etcdctl endpoint health

read -rsp $'\nPress any key to continue...\n' -n1

etcdctl endpoint status --write-out=table
