# Live demo scripts

Scripts use [demo-magic.sh](https://github.com/paxtonhare/demo-magic) to simulate typing.

## Before the talk

```bash
# Start the lab cluster (3 etcd nodes in Docker with 3 MB quota)
docker compose up -d

# Export endpoints
export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383

# Verify
etcdctl endpoint health
```

## Demo order (matches slide order)

| # | Script | Slide | Terminals |
|---|--------|-------|-----------|
| 1 | `01-cluster-intro.sh` | Getting to know our cluster | 1 |
| 2a | `02a-basics-watch.sh` | The basics: put, get, watch | T1 (watch) |
| 2b | `02b-basics-trigger.sh` | The basics (trigger) | T2 (put) |
| 3 | `03-leases.sh` | Leases: TTL-based key expiration | 1 |
| 4 | `04-db-grow.sh` | Watch the DB grow | 1 |
| 5 | `05-quota.sh` | Real scenario: the 2 GB limit | 1 |
| 6 | `06-compact.sh` | Compaction ≠ Defragmentation | 1 |
| 7 | `07-benchmark.sh` | Benchmark and disk health | 1 |
| 8 | `08-lose-nodes.sh` | Losing nodes: one, then two | 1 |
| 9 | `09-restarted-node.sh` | When a restarted node can't reconcile | 1 |
| 10 | `10-snapshot.sh` | Snapshot: backup and restore | 1 |

## Usage

In the terminal during the talk:

```bash
./demos/01-cluster-intro.sh
```

Press **ENTER** to reveal and execute each command.

## Reset between rehearsals

```bash
./demos/00-reset.sh
```

## Tips during the talk

- Use a large terminal font (18pt+)
- Set `TYPE_SPEED` at top of script if default feels slow (default is ~20)
- Press `Ctrl+C` to skip a command or abort
