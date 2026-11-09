# sdata TM1 Database Snapshot

This directory contains a point-in-time snapshot of the **sdata** Planning Analytics (TM1) server.
It is intended to serve as a **change-control baseline** — commit it to git and compare future
snapshots against it to detect structural or configuration drift.

## Directory Layout

```
sdata-snapshot/
├── README.md                  # This file
├── snapshot-metadata.json     # Snapshot timestamp and server info
├── cubes/
│   ├── <CubeName>.json        # Cube metadata: dimensions, flags (rules, drill, security)
│   └── ...
├── cube-views/
│   ├── <CubeName>/
│   │   ├── <ViewName>.json    # View metadata
│   │   └── ...
│   └── ...
└── processes/
    ├── <ProcessName>.json     # Process metadata and parameters
    └── ...
```

## How to Use for Change Control

### 1. Take a fresh snapshot
Re-run the Bob task "snapshot sdata database" to regenerate all files from the live server.

### 2. Compare with git
```bash
git diff HEAD -- sdata-snapshot/
```
Any added, removed, or modified files represent changes to the TM1 database.

### 3. Specific things tracked
| File type | What changes are detected |
|-----------|--------------------------|
| `cubes/*.json` | Cube added/removed, dimensions changed, rules/drill flag toggled |
| `cube-views/<cube>/*.json` | View added/removed |
| `processes/*.json` | Process added/removed, parameters added/removed/changed |

## Taking a New Snapshot for Comparison
Ask Bob: *"Take a new snapshot of sdata and compare it to the baseline"*

## Snapshot Taken
See `snapshot-metadata.json` for the exact timestamp.
