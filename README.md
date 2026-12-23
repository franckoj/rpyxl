# RPyXL: A High-Performance, Rust-Powered Alternative to openpyxl

[![CI](https://github.com/franckoj/rpyxl/actions/workflows/ci.yml/badge.svg)](https://github.com/franckoj/rpyxl/actions/workflows/ci.yml)
[![PyPI](https://img.shields.io/pypi/v/rpyxl.svg)](https://pypi.org/project/rpyxl/)
[![Downloads](https://static.pepy.tech/badge/rpyxl)](https://pepy.tech/project/rpyxl)
[![Monthly Downloads](https://img.shields.io/pypi/dm/rpyxl.svg)](https://clickpy.clickhouse.com/dashboard/rpyxl)
[![License](https://img.shields.io/badge/license-MIT%20OR%20Apache--2.0-blue.svg)](LICENSE)
[![Python Versions](https://img.shields.io/badge/python-3.9%20%7C%203.10%20%7C%203.11%20%7C%203.12%20%7C%203.13-blue)](https://pypi.org/project/rpyxl/)
[![Rust](https://img.shields.io/badge/rust-2021%20edition-orange.svg)](https://www.rust-lang.org/)
[![ABI3](https://img.shields.io/badge/wheels-ABI3%20Universal-green.svg)](https://github.com/franckoj/rpyxl)

RPyXL is a high-performance Python spreadsheet library providing a drop-in **[openpyxl](https://foss.heptapod.net/openpyxl/openpyxl)-compatible API**, powered by a memory-efficient Rust core built with [PyO3](https://pyo3.rs/) and [Maturin](https://www.maturin.rs/).

**Version 0.6.0** delivers major speed, CPU, and memory optimizations across the entire Rust + Python stack—achieving up to **4.02x faster** bulk styled writes (**18.0x faster** than openpyxl), **6.77x faster** styled workbook saves (**0.21 s** vs 1.42 s on 250k cells), **49% lower peak RSS** on styled writes (now **47 MB lower** than openpyxl), **2.15x faster** read-only streaming (**-54% CPU**), pure-Rust `zlib-rs` compression, and **zero-copy Apache Arrow C Data Interface** ingestion (`__arrow_c_stream__`)—with only `+0.1 MB` wheel size growth (`1.3 MB` → `1.4 MB`).

---

## Performance Highlights: openpyxl 3.1.5 vs RPyXL 0.5.1 vs RPyXL 0.6.0

The following isolated-subprocess benchmarks (5 repeats + warmup per `rpyxl` run, 3 repeats for `openpyxl`, Linux `x86_64`, 4 cores, Python 3.12, Rust 1.100 with `opt-level=3` and `lto="fat"`) compare wall-clock median, total CPU time (`user + sys`), kernel peak RSS, and output file size:

### 1. Head-to-Head Suite (50,000 rows × 5 cols = 250,000 cells; Multi-Sheet = 500,000 cells)

| Workload Scenario | `openpyxl 3.1.5` | `rpyxl 0.5.1` | **`rpyxl 0.6.0`** | vs `v0.5.1` | vs `openpyxl` | CPU Δ (vs `0.5.1`) | Peak RSS Δ (vs `0.5.1`) | Output Size |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **Plain Write** (50k×5) | 6.002 s | 0.463 s | **0.368 s** | **1.26x** | **16.3x** | 0.489 → **0.401 s** (−18%) | 115.3 → **114.0 MB** (−1%) | 1,513 → **1,489 KB** |
| **Batch Append** (`append_rows`) | — | 0.466 s | **0.361 s** | **1.29x** | — | 0.490 → **0.383 s** (−22%) | 123.8 → **113.9 MB** (−8%) | 1,513 → **1,489 KB** |
| **Write-Only** (50k×5) | 6.094 s | 0.353 s | **0.254 s** | **1.39x** | **24.0x** | 0.351 → **0.250 s** (−29%) | 37.4 → 38.9 MB (+4%) | 1,510 → **1,489 KB** |
| **Styled Write** (50k×5) | 12.457 s | 4.954 s | **2.589 s** | **1.91x** | **4.8x** | 4.969 → **2.568 s** (−48%) | 228.0 → **115.5 MB** (**−49%**) | 1,538 → **1,532 KB** |
| **Styled Save Phase** (250k cells) | 5.985 s | 1.422 s | **0.210 s** | **6.77x** | **28.5x** | — | — | — |
| **Styled Bulk** (`apply_style`) | 12.457 s | 2.783 s | **0.691 s** | **4.02x** | **18.0x** | 2.813 → **0.733 s** (**−74%**) | 236.4 → **115.4 MB** (**−51%**) | 1,538 → **1,532 KB** |
| **Standard Read** (50k×5) | 7.239 s | 0.620 s | **0.470 s** | **1.32x** | **15.4x** | 0.615 → **0.464 s** (−25%) | 87.9 → **87.8 MB** (0%) | — |
| **Read-Only Stream** (50k×5) | 6.746 s | 0.604 s | **0.281 s** | **2.15x** | **24.0x** | 0.785 → **0.358 s** (**−54%**) | 37.4 → 38.9 MB (+4%) | — |
| **Multi-Sheet Write** (4×25k×5) | 12.035 s | 0.877 s | **0.669 s** | **1.31x** | **18.0x** | 0.954 → **0.726 s** (−24%) | 199.8 → **168.2 MB** (**−16%**) | 3,026 → **2,978 KB** |
| **Multi-Sheet Read** (4×25k×5) | 14.378 s | 0.484 s | **0.426 s** | **1.14x** | **33.7x** | 1.309 → **1.042 s** (−20%) | 182.1 → **174.3 MB** (−4%) | — |
| **Arrow Write** (50k×5) | — | 0.486 s | **0.339 s** | **1.43x** | — | 0.514 → **0.369 s** (−28%) | 194.5 → **182.6 MB** (−6%) | 1,513 → **1,489 KB** |

> Styled write peak RSS in **v0.6.0 (115.5 MB)** is now **47.4 MB lower than `openpyxl 3.1.5` (162.9 MB)**.

### 2. Graphical Benchmark Results

![Wall Time and Speedup: rpyxl v0.5.1 vs v0.6.0](benchmarks/reports/v060_wall_time_comparison.png)

![CPU Efficiency and Peak Memory RSS: rpyxl v0.5.1 vs v0.6.0](benchmarks/reports/v060_cpu_and_memory_comparison.png)

![Head-to-Head vs openpyxl 3.1.5 and Styled Build vs Save Breakdown](benchmarks/reports/v060_openpyxl_and_styled_breakdown.png)

### 3. Cross-Library Roundtrip Fidelity

| Serialization Direction | Cells Tested | Content Verified | Mismatches | Fidelity Status |
| :--- | :---: | :--- | :---: | :---: |
| **RPyXL Write $\rightarrow$ openpyxl Read** | 5,000 cells | String, Int, Float, Bool, Datetime | **0** | **100% PERFECT** |
| **openpyxl Write $\rightarrow$ RPyXL Read** | 5,000 cells | String, Int, Float, Bool, Datetime | **0** | **100% PERFECT** |

---

## What's New in Version 0.6.0 (vs 0.5.1)

| Capability / Subsystem | Prior Release (0.5.1) | Current Release (0.6.0) | Optimization Impact |
| :--- | :---: | :---: | :--- |
| **Native Rust Style Pool** | Per-cell Python `CellMetadata` + 3 save-time passes | Rust `native_style_pool` + integer transition table + lazy flush | 🚀 **6.77x faster styled save** (0.21 s), **4.02x faster bulk**, **−49% peak RSS** |
| **Compression & I/O** | `miniz_oxide` + unbuffered temp file | Pure-Rust `zlib-rs` + 128 KiB `BufWriter` + `lto="fat"` | ⚡ **1.26x–1.43x faster** across reads/writes, smaller `.xlsx` files |
| **Batched Read-Only Streaming** | 1 row per `mpsc` message, GIL drop per row | 128-row batched `VecDeque` + single ZIP security check | ⚡ **2.15x faster** streaming reads (**−54% CPU**) |
| **Single-Pass XML & Streaming Writer** | Triple attribute scan + full-sheet XML `String` | Short-circuited framing + single-pass attrs + chunked `ZipWriter` | 🧠 Lower peak RAM and faster editable `load_workbook()` |
| **Arrow C Data Interface** | Row-by-row Python boxing for DataFrames | Zero-dependency `__arrow_c_stream__` (`append_arrow()`) | 🔥 Zero per-cell Python boxing for Polars, PyArrow, and Pandas |
| **Reader & PyO3 Hot Loops** | Per-cell date format parsing, uncached `datetime` | Precomputed `Styles::xf_flags`, `fast-float2`, `memchr`, `FxHashMap`, `GILOnceCell` | ⚡ **−18% to −29% CPU** on plain, read, and write-only workloads |

---

## Migration for Supported Workflows

For existing projects using `openpyxl`, simply swap the import:

```python
# Before
import openpyxl

# After
import rpyxl as openpyxl

# Standard workflow works identically
wb = openpyxl.load_workbook("financial_report.xlsx", data_only=True)
ws = wb.active
print(ws["A1"].value)
```

See the [Migration Guide](docs/migration_guide.md) for comprehensive patterns and edge cases.

---

## Quick Start

### 1. In-Memory Workbook Writing

```python
import rpyxl

wb = rpyxl.Workbook()
ws = wb.active
ws.title = "Sales"

ws["A1"] = "Employee"
ws["B1"] = "Revenue"
ws.append(["Alice", 15400.50])
ws.append(["Bob", 22900.75])

# Subscript access and coordinates
ws.cell(row=4, column=1, value="Charlie")
ws.cell(row=4, column=2, value=18300.00)

wb.save("sales_report.xlsx")
```

### 2. High-Speed Batch Row Ingestion (`append_rows`)

Ingest massive tabular datasets at over **2,000,000+ cells/sec** using zero-allocation batch buffering:

```python
import rpyxl

wb = rpyxl.Workbook()
ws = wb.active

records = [
    [f"ID_{i:06d}", i * 10, round(i * 1.25, 2), i % 2 == 0]
    for i in range(1, 100_001)
]

# Ingest all rows in a single native pass
ws.append_rows(records)  # Alias: ws.extend(records)

# Configurable compression level (1 for ultra-fast saves, 6 for standard compact files)
wb.save("bulk_data.xlsx", compression_level=6)
```

### 3. High-Throughput Streaming Writer (`write_only=True`)

Low-memory streaming writer for huge datasets:

```python
import rpyxl
from datetime import datetime

wb = rpyxl.Workbook(write_only=True)
ws = wb.create_sheet("Transactions")

ws.append(["Transaction_ID", "Timestamp", "Amount", "Verified"])

for i in range(1, 100_001):
    ws.append([f"TX_{i:06d}", datetime.now(), i * 19.99, i % 2 == 0])

wb.save("transactions.xlsx")
```

### 4. Streaming Reader (`read_only=True`)

Iterate worksheet rows on demand with minimal memory footprint:

```python
import rpyxl

with rpyxl.load_workbook("transactions.xlsx", read_only=True) as wb:
    ws = wb.active
    for row in ws.iter_rows(values_only=True):
        tx_id, ts, amount, verified = row
        # Process record
```

### 5. Advanced Slicing & Iteration

```python
# 2D tuple of Cell instances
grid = ws["A1:C10"]

# Native streaming row and column iterators
for row in ws.iter_rows(min_row=1, max_row=100, values_only=False):
    for cell in row:
        val = cell.value

# Column and Row ranges
col_a = ws["A"]       # 1D tuple of cells in column A
cols_ab = ws["A:B"]   # 2D tuple of column tuples
row_1 = ws[1]         # 1D tuple of cells in row 1
rows_1_5 = ws[1:5]    # 2D tuple of row tuples
```

---

## Installation

### From Pre-Built Wheels (ABI3)

```bash
pip install rpyxl
```

_Requires Python 3.9 or newer. ABI3 wheels target Linux (x86_64 and aarch64), macOS (Apple Silicon and Intel), and Windows x64._

### From Source

```bash
git clone https://github.com/franckoj/rpyxl.git
cd rpyxl
pip install maturin
maturin develop --release
```

---

## Testing & Quality Gates

Deterministic quality gates ensure 100% test passing, clean linting, and formatting:

```bash
# 1. Python Linting & Formatting (Ruff)
ruff check python/ tests/ benchmarks/
ruff format --check python/ tests/ benchmarks/

# 2. Rust Formatting & Clippy Linter
cargo fmt --all -- --check
cargo clippy --workspace --all-targets -- -D warnings

# 3. Full Automated Test Suite (507 tests: 434 unit + 73 compatibility)
pytest tests/unit/ tests/compatibility/

# 4. Comprehensive Benchmark Suite
python benchmarks/live_benchmark.py
python benchmarks/benchmark_people_write.py
python benchmarks/bench_batch_append.py
python benchmarks/bench_styled_sweep.py
```

---

## Architecture Overview

```mermaid
graph TD
    A[Python Application] -->|Import rpyxl| B[Python Compatibility Layer]
    B --> C[rpyxl._core PyO3 Bindings]
    C --> D[rpyxl-core: Sparse BTreeMap Cell Store]
    C --> E[rpyxl-ooxml: Native XML Reader and Writer]
    E --> F[Direct ZIP & XML Streaming]
    D -->|Rayon Multi-Threading| E
```

- **`rpyxl-core`**: Pure Rust workbook and sparse cell coordinate model (`BTreeMap<(row, col), Cell>`).
- **`rpyxl-ooxml`**: High-speed ECMA-376 XML parser/generator with `itoa`, `ryu`, and `rayon`.
- **`rpyxl-python`**: Thread-safe PyO3 bindings with ABI3 multi-Python version support and native streaming iterators.
- **`python/rpyxl`**: Python public layer replicating openpyxl classes, styles, and exceptions with versioned value caching.

---

## Documentation & Phase Reports

- [Release Changelog](CHANGELOG.md): Exhaustive release history and version notes.
- [Development Changelog](docs/development_progress.md): Chronological engineering milestones.
- [API Reference Manual](docs/api_reference.md): Detailed signatures and parameter reference.
- [openpyxl Migration Guide](docs/migration_guide.md): Drop-in patterns, edge cases, and best practices.
- [API Compatibility Matrix](docs/compatibility_matrix.md): Exhaustive openpyxl vs RPyXL feature matrix.
- [Security Architecture & Threat Model](docs/security.md): Hardening against ZIP bombs, XXE, and malformed files.
- [Future Backend Plan](docs/future_backend_plan.md): Staged writer and reader backend evaluation.

---

## License

Licensed under either of:

- Apache License, Version 2.0 ([LICENSE-APACHE](LICENSE) or http://www.apache.org/licenses/LICENSE-2.0)
- MIT license ([LICENSE-MIT](LICENSE) or http://opensource.org/licenses/MIT)

at your option.
