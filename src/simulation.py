"""
DMA Pipeline Simulation (COA Mini Project)

Compares two ways of loading compressed assets from an NVMe SSD into GPU VRAM:
  1. Traditional: SSD -> DMA -> System RAM -> CPU decompresses -> PCIe -> GPU VRAM
  2. DirectStorage: SSD -> Direct DMA -> GPU buffer -> GPU parallel decompress -> VRAM
"""

import hashlib
import json
import os
import random
import zlib
from concurrent.futures import ThreadPoolExecutor

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

SRC_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(SRC_DIR, "assets")
os.makedirs(OUT_DIR, exist_ok=True)

# Hardware parameters (NVMe Gen4 + PCIe 4.0 + GPU shader decompression)
NVME_GBPS = 7.0
PCIE_GBPS = 32.0
CPU_1C_MBPS = 420.0
CPU_4C_MBPS = 1600.0
GPU_GBPS = 10.0
COMP_RATIO = 3.3
DMA_META_MS = 0.5
CHUNK_BYTES = 64 * 1024
GPU_WORKERS = 16
BENCH_SIZES_MB = [16, 32, 64, 128, 256, 512, 1024]

COLORS = {
    "bg": "#FFFFFF",
    "panel": "#F8FAFC",
    "border": "#CBD5E1",
    "grid": "#E2E8F0",
    "trad": "#DC2626",
    "trad_mc": "#D97706",
    "modern": "#059669",
    "accent": "#2563EB",
    "cyan": "#0891B2",
    "purple": "#7C3AED",
    "text": "#0F172A",
    "subtext": "#475569",
    "white": "#FFFFFF",
}


def make_descriptor(index, dst_addr, length_bytes, bus_path):
    """Create one scatter-gather DMA descriptor dictionary."""
    return {
        "index": index,
        "src_lba": f"NVMe:LBA+{index * 128:04X}",
        "dst_addr": dst_addr,
        "length_bytes": length_bytes,
        "bus_path": bus_path,
    }


def generate_test_asset(size_bytes):
    """Create a mixed test binary (65% repeating pattern + 35% random bytes)."""
    rnd = random.Random(42)
    struct_len = int(size_bytes * 0.65)
    tile = bytes((i * 7 + (i // 16) * 13) % 256 for i in range(4096))
    structured = (tile * (struct_len // len(tile) + 1))[:struct_len]
    entropy = rnd.randbytes(size_bytes - struct_len)
    return structured + entropy


def run_live_prototype(asset_size_mb=8):
    """
    Splits an 8 MB file into 64 KB blocks, compresses them with zlib, runs both
    simulated pipelines, and verifies SHA-256 parity in simulated VRAM.
    """
    raw_size = asset_size_mb * 1024 * 1024
    raw_asset = generate_test_asset(raw_size)
    orig_hash = hashlib.sha256(raw_asset).hexdigest()

    chunks = [raw_asset[i:i + CHUNK_BYTES] for i in range(0, raw_size, CHUNK_BYTES)]
    disk_chunks = [zlib.compress(ch, level=6) for ch in chunks]
    comp_total = sum(len(c) for c in disk_chunks)

    trad_descs = [
        make_descriptor(i, f"RAM:0x{0x10000000 + i * CHUNK_BYTES:08X}", len(c), "NVMe -> PCIe -> DRAM")
        for i, c in enumerate(disk_chunks)
    ]
    vram_trad = b"".join(zlib.decompress(c) for c in disk_chunks)
    trad_hash = hashlib.sha256(vram_trad).hexdigest()

    mod_descs = [
        make_descriptor(i, f"GPU_BAR1:0x{0x80000000 + i * CHUNK_BYTES:08X}", len(c), "NVMe -> PCIe P2P -> GPU VRAM")
        for i, c in enumerate(disk_chunks)
    ]
    with ThreadPoolExecutor(max_workers=GPU_WORKERS) as pool:
        vram_modern = b"".join(pool.map(zlib.decompress, disk_chunks))
    mod_hash = hashlib.sha256(vram_modern).hexdigest()

    dram_trad_bytes = (2 * comp_total) + (2 * raw_size)
    dram_mod_bytes = len(mod_descs) * 64

    return {
        "asset_size_mb": asset_size_mb,
        "raw_bytes": raw_size,
        "compressed_bytes": comp_total,
        "actual_compression_ratio": round(raw_size / comp_total, 2),
        "block_size_kb": CHUNK_BYTES // 1024,
        "total_blocks": len(disk_chunks),
        "total_descriptors": len(mod_descs),
        "original_sha256": orig_hash,
        "traditional_vram_sha256": trad_hash,
        "modern_vram_sha256": mod_hash,
        "bit_exact_verified": (orig_hash == trad_hash == mod_hash),
        "dram_trad_mb": round(dram_trad_bytes / (1024 ** 2), 2),
        "dram_mod_kb": round(dram_mod_bytes / 1024, 2),
        "sample_trad_descriptor": trad_descs[0],
        "sample_mod_descriptor": mod_descs[0],
    }


def time_ms(size_bytes, bytes_per_sec):
    """Convert a transfer of size_bytes at bytes_per_sec into milliseconds."""
    return (size_bytes / bytes_per_sec) * 1000.0


def calc_cpu_pipeline(size_mb, cpu_mbps, cpu_pct):
    """Compute timing and RAM traffic for the traditional CPU pipeline."""
    raw = size_mb * 1024 * 1024
    comp = int(raw / COMP_RATIO)
    dma = time_ms(comp, NVME_GBPS * 1e9)
    decomp = time_ms(raw, cpu_mbps * 1e6)
    pcie = time_ms(raw, PCIE_GBPS * 1e9)
    total = dma + decomp + pcie
    return {
        "total_ms": round(total, 2),
        "dma_ms": round(dma, 2),
        "decomp_ms": round(decomp, 2),
        "pcie_ms": round(pcie, 2),
        "throughput_gbps": round((raw / 1e9) / (total / 1000.0), 3),
        "cpu_pct": cpu_pct,
        "dram_traffic_mb": round((2 * comp + 2 * raw) / (1024 ** 2), 1),
    }


def calc_gpu_pipeline(size_mb):
    """Compute timing and host descriptor traffic for DirectStorage GPU loading."""
    raw = size_mb * 1024 * 1024
    comp = int(raw / COMP_RATIO)
    dma = time_ms(comp, NVME_GBPS * 1e9)
    decomp = time_ms(raw, GPU_GBPS * 1e9)
    total = dma + decomp + DMA_META_MS
    return {
        "total_ms": round(total, 2),
        "dma_ms": round(dma, 2),
        "decomp_ms": round(decomp, 2),
        "meta_ms": DMA_META_MS,
        "throughput_gbps": round((raw / 1e9) / (total / 1000.0), 3),
        "cpu_pct": 5.0,
        "dram_traffic_mb": round(((raw / CHUNK_BYTES) * 64) / (1024 ** 2), 3),
    }


def run_benchmark_suite():
    """Run timing comparisons across 16 MB to 1024 MB asset sizes."""
    rows = []
    print(f"\n{'Size':>8} | {'Trad 1C':>10} | {'Trad 4C':>10} | {'Modern GPU':>10} | {'vs 1C':>7} | {'vs 4C':>7} | {'Mod TP':>9}")
    print("-" * 78)
    for mb in BENCH_SIZES_MB:
        t1 = calc_cpu_pipeline(mb, CPU_1C_MBPS, 100.0)
        t4 = calc_cpu_pipeline(mb, CPU_4C_MBPS, 90.0)
        mg = calc_gpu_pipeline(mb)
        mg["speedup_vs_1c"] = round(t1["total_ms"] / mg["total_ms"], 2)
        mg["speedup_vs_4c"] = round(t4["total_ms"] / mg["total_ms"], 2)
        print(
            f"{mb:>5} MB | {t1['total_ms']:>7.1f} ms | {t4['total_ms']:>7.1f} ms | "
            f"{mg['total_ms']:>7.1f} ms | {mg['speedup_vs_1c']:>5.1f}x | {mg['speedup_vs_4c']:>5.1f}x | {mg['throughput_gbps']:>6.2f} GB/s"
        )
        rows.append({
            "size_mb": mb,
            "label": f"{mb} MB" if mb < 1024 else "1024 MB (1 GB)",
            "trad_1c": t1,
            "trad_4c": t4,
            "modern_gpu": mg,
        })
    return rows


def style_ax(ax, title="", ylabel=""):
    """Apply clean light styling to one chart subplot."""
    ax.set_facecolor(COLORS["panel"])
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_edgecolor(COLORS["border"])
    ax.tick_params(colors=COLORS["text"], labelsize=9.5)
    ax.grid(axis="y", color=COLORS["border"], alpha=0.55, linestyle="--", linewidth=0.7)
    ax.set_axisbelow(True)
    if title:
        ax.set_title(title, color=COLORS["text"], fontsize=12, fontweight="bold", pad=10)
    if ylabel:
        ax.set_ylabel(ylabel, color=COLORS["subtext"], fontsize=9.5, labelpad=6)


def add_bar_labels(ax, bars, fmt="{:.0f}", color=COLORS["text"], fontsize=8):
    """Place formatted numeric labels cleanly above each bar."""
    dy = ax.get_ylim()[1] * 0.018
    for b in bars:
        h = b.get_height()
        ax.text(b.get_x() + b.get_width() / 2, h + dy, fmt.format(h),
                ha="center", va="bottom", color=color, fontsize=fontsize, fontweight="bold")


def plot_charts(rows):
    """Generate a clean 4-panel light-mode chart (2400 x 1600 px, 1.50 ratio)."""
    labels = [f"{r['size_mb']} MB" if r["size_mb"] < 1024 else "1 GB" for r in rows]
    x = list(range(len(rows)))

    fig, axes = plt.subplots(2, 2, figsize=(15, 10), facecolor=COLORS["bg"])
    fig.suptitle("DMA Pipeline Benchmark: Traditional CPU vs DirectStorage GPU",
                 color=COLORS["text"], fontsize=17, fontweight="bold", y=0.965)
    fig.text(
        0.5, 0.932,
        f"NVMe Gen4 ({NVME_GBPS} GB/s)  |  PCIe 4.0 ({PCIE_GBPS} GB/s)  |  Ratio ({COMP_RATIO}x)  |  "
        f"CPU ({int(CPU_1C_MBPS)} / {int(CPU_4C_MBPS)} MB/s)  |  GPU ({GPU_GBPS} GB/s)",
        ha="center", color=COLORS["subtext"], fontsize=10
    )
    fig.subplots_adjust(left=0.065, right=0.975, top=0.865, bottom=0.065, hspace=0.30, wspace=0.18)

    # Panel 1: Total Load Time
    ax1 = axes[0, 0]
    w = 0.27
    t1_tot = [r["trad_1c"]["total_ms"] for r in rows]
    t4_tot = [r["trad_4c"]["total_ms"] for r in rows]
    mg_tot = [r["modern_gpu"]["total_ms"] for r in rows]
    ax1.set_ylim(0, max(t1_tot) * 1.18)
    b1 = ax1.bar([i - w for i in x], t1_tot, w, label="1-Core CPU (420 MB/s)", color=COLORS["trad"])
    b2 = ax1.bar(x, t4_tot, w, label="4-Core CPU (1.6 GB/s)", color=COLORS["trad_mc"])
    b3 = ax1.bar([i + w for i in x], mg_tot, w, label="DirectStorage GPU (10 GB/s)", color=COLORS["modern"])
    ax1.set_xticks(x)
    ax1.set_xticklabels(labels)
    style_ax(ax1, "Total Load Time (Lower is Better)", "Time (ms)")
    add_bar_labels(ax1, b1, "{:.0f}", COLORS["trad"], 7.5)
    add_bar_labels(ax1, b2, "{:.0f}", COLORS["trad_mc"], 7.5)
    add_bar_labels(ax1, b3, "{:.0f}", COLORS["modern"], 8.0)
    ax1.legend(fontsize=8.5, facecolor=COLORS["bg"], edgecolor=COLORS["border"], loc="upper left")

    # Panel 2: DirectStorage Speedup
    ax2 = axes[0, 1]
    sp_1c = [r["modern_gpu"]["speedup_vs_1c"] for r in rows]
    sp_4c = [r["modern_gpu"]["speedup_vs_4c"] for r in rows]
    w2 = 0.36
    ax2.set_ylim(0, max(sp_1c) * 1.20)
    s1 = ax2.bar([i - w2 / 2 for i in x], sp_1c, w2, label="Speedup vs 1-Core CPU", color=COLORS["modern"])
    s2 = ax2.bar([i + w2 / 2 for i in x], sp_4c, w2, label="Speedup vs 4-Core CPU", color=COLORS["accent"])
    ax2.axhline(1.0, color=COLORS["trad"], linestyle="--", linewidth=1.3, label="Baseline (1.0x)")
    ax2.set_xticks(x)
    ax2.set_xticklabels(labels)
    style_ax(ax2, "DirectStorage Speedup (Higher is Better)", "Speedup (x faster)")
    add_bar_labels(ax2, s1, "{:.1f}x", COLORS["modern"], 8.0)
    add_bar_labels(ax2, s2, "{:.1f}x", COLORS["accent"], 8.0)
    ax2.legend(fontsize=8.5, facecolor=COLORS["bg"], edgecolor=COLORS["border"], loc="upper left")

    # Panel 3: Where Time Goes (512 MB Asset)
    ax3 = axes[1, 0]
    r512 = rows[5]
    t1_r, t4_r, mg_r = r512["trad_1c"], r512["trad_4c"], r512["modern_gpu"]
    bars_info = [
        ("Trad 1-Core", [("NVMe DMA", t1_r["dma_ms"], COLORS["accent"]),
                         ("CPU Decompress", t1_r["decomp_ms"], COLORS["trad"]),
                         ("PCIe Copy", t1_r["pcie_ms"], COLORS["trad_mc"])]),
        ("Trad 4-Core", [("NVMe DMA", t4_r["dma_ms"], COLORS["accent"]),
                         ("CPU Decompress", t4_r["decomp_ms"], COLORS["trad"]),
                         ("PCIe Copy", t4_r["pcie_ms"], COLORS["trad_mc"])]),
        ("DirectStorage", [("Direct DMA", mg_r["dma_ms"], COLORS["cyan"]),
                           ("GPU Decompress", mg_r["decomp_ms"], COLORS["modern"]),
                           ("Queue/Meta", mg_r["meta_ms"], COLORS["purple"])]),
    ]
    seen = set()
    ax3.set_ylim(0, t1_r["total_ms"] * 1.18)
    for pos, (_, segs) in enumerate(bars_info):
        bot = 0.0
        for sname, sval, scol in segs:
            lbl = sname if sname not in seen else None
            seen.add(sname)
            ax3.bar(pos, sval, bottom=bot, width=0.48, color=scol, label=lbl)
            if sval >= t1_r["total_ms"] * 0.035:
                ax3.text(pos, bot + sval / 2, f"{sval:.0f} ms", ha="center", va="center",
                         color=COLORS["white"], fontsize=8.5, fontweight="bold")
            bot += sval
        ax3.text(pos, bot + t1_r["total_ms"] * 0.02, f"Total: {bot:.0f} ms",
                 ha="center", va="bottom", color=COLORS["text"], fontsize=9, fontweight="bold")
    ax3.set_xticks([0, 1, 2])
    ax3.set_xticklabels([b[0] for b in bars_info])
    style_ax(ax3, "Where Time Goes (512 MB Asset)", "Time (ms)")
    ax3.legend(fontsize=8, facecolor=COLORS["bg"], edgecolor=COLORS["border"], loc="upper right")

    # Panel 4: CPU Spike & RAM Overhead
    ax4 = axes[1, 1]
    cpu_vals = [100.0, 90.0, 5.0]
    dram_vals = [100.0, 100.0, 0.01]
    px = [0, 1, 2]
    w4 = 0.34
    ax4.set_ylim(0, 134)
    c_bars = ax4.bar([i - w4 / 2 - 0.015 for i in px], cpu_vals, w4, label="CPU Load (%)", color=COLORS["trad"])
    d_bars = ax4.bar([i + w4 / 2 + 0.015 for i in px], dram_vals, w4, label="Host RAM Staging (%)", color=COLORS["purple"])
    ax4.set_xticks(px)
    ax4.set_xticklabels(["Trad 1-Core", "Trad 4-Core", "DirectStorage"])
    style_ax(ax4, "CPU Spike and RAM Overhead (Lower is Better)", "Percentage (%)")
    add_bar_labels(ax4, c_bars, "{:.0f}%", COLORS["trad"], 8.5)
    for b, v in zip(d_bars, dram_vals):
        lbl = "0%\n(Skipped)" if v < 1 else "100%\n(4 Passes)"
        ax4.text(b.get_x() + b.get_width() / 2, v + 2.5, lbl, ha="center", va="bottom",
                 color=COLORS["modern"] if v < 1 else COLORS["purple"], fontsize=8, fontweight="bold")
    ax4.legend(fontsize=8.5, facecolor=COLORS["bg"], edgecolor=COLORS["border"], loc="upper right")

    out = os.path.join(OUT_DIR, "benchmark_results.png")
    fig.savefig(out, dpi=160, facecolor=COLORS["bg"])
    plt.close(fig)
    print("  [OK] benchmark_results.png saved")


def plot_architecture():
    """Generate a clean light-mode architecture diagram (2400 x 1200 px, 2.00 ratio)."""
    fig, axes = plt.subplots(1, 2, figsize=(16, 8), facecolor=COLORS["bg"])
    fig.suptitle("Pipeline Architecture: Traditional CPU vs DirectStorage GPU",
                 color=COLORS["text"], fontsize=16.5, fontweight="bold", y=0.955)
    fig.subplots_adjust(left=0.03, right=0.97, top=0.87, bottom=0.04, wspace=0.10)

    def draw_box(ax, x, y, w, h, title, sub, edge_col, fill_col):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.12",
                                    linewidth=2.0, edgecolor=edge_col, facecolor=fill_col, zorder=3))
        ax.text(x + w / 2, y + h / 2 + 0.20, title,
                ha="center", va="center", color=COLORS["text"], fontsize=11, fontweight="bold", zorder=4)
        ax.text(x + w / 2, y + h / 2 - 0.24, sub,
                ha="center", va="center", color=COLORS["subtext"], fontsize=8.8, zorder=4)

    def draw_arrow(ax, x1, y1, x2, y2, label, col):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="-|>", color=col, lw=2.3, mutation_scale=16), zorder=2)
        ax.text((x1 + x2) / 2 + 0.35, (y1 + y2) / 2, label, ha="left", va="center", color=col,
                fontsize=8.8, fontweight="bold",
                bbox=dict(boxstyle="round,pad=0.22", facecolor=COLORS["bg"], edgecolor=col, lw=0.9), zorder=5)

    for ax in axes:
        ax.set_facecolor(COLORS["bg"])
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10.6)
        ax.axis("off")

    ax_l, ax_r = axes
    ax_l.text(5.0, 10.2, "TRADITIONAL PIPELINE (CPU Bottleneck)",
              ha="center", va="center", color=COLORS["trad"], fontsize=13, fontweight="bold")
    draw_box(ax_l, 1.4, 8.2, 4.6, 1.05, "NVMe SSD", "Compressed Files (3.3x)", COLORS["accent"], "#EFF6FF")
    draw_box(ax_l, 1.4, 6.0, 4.6, 1.05, "System RAM", "4 Memory Passes", COLORS["purple"], "#F5F3FF")
    draw_box(ax_l, 1.4, 3.8, 4.6, 1.05, "CPU (Bottleneck)", "420 MB/s | 100% Load", COLORS["trad"], "#FEF2F2")
    draw_box(ax_l, 1.4, 1.6, 4.6, 1.05, "GPU VRAM", "Decompressed Assets", COLORS["modern"], "#ECFDF5")
    draw_box(ax_l, 6.9, 7.1, 2.7, 1.05, "DMA Controller", "SSD -> RAM Only", COLORS["accent"], "#EFF6FF")
    draw_arrow(ax_l, 3.7, 8.08, 3.7, 7.18, "1. DMA (7 GB/s)", COLORS["accent"])
    draw_arrow(ax_l, 3.7, 5.88, 3.7, 4.98, "2. CPU Reads/Writes", COLORS["trad_mc"])
    draw_arrow(ax_l, 3.7, 3.68, 3.7, 2.78, "3. PCIe Copy (32 GB/s)", COLORS["trad_mc"])
    ax_l.annotate("", xy=(6.15, 7.62), xytext=(6.78, 7.62),
                  arrowprops=dict(arrowstyle="-|>", color=COLORS["accent"], lw=1.6, ls="--"))
    ax_l.text(5.0, 0.72, "Slow load screens + CPU spike + 4x RAM traffic",
              ha="center", va="center", color=COLORS["trad"], fontsize=10, fontweight="bold")

    ax_r.text(5.0, 10.2, "MODERN PIPELINE (DirectStorage)",
              ha="center", va="center", color=COLORS["modern"], fontsize=13, fontweight="bold")
    draw_box(ax_r, 1.0, 8.2, 4.6, 1.05, "NVMe SSD", "64 KB GDeflate Blocks", COLORS["cyan"], "#ECFEFF")
    draw_box(ax_r, 1.0, 6.0, 4.6, 1.05, "GPU Scratch Buffer", "In VRAM (Skips System RAM)", COLORS["cyan"], "#ECFEFF")
    draw_box(ax_r, 1.0, 3.8, 4.6, 1.05, "GPU Shaders", "Parallel 10 GB/s Decode", COLORS["modern"], "#ECFDF5")
    draw_box(ax_r, 1.0, 1.6, 4.6, 1.05, "GPU VRAM (Ready)", "Textures / AI Weights Ready", COLORS["modern"], "#ECFDF5")
    draw_box(ax_r, 6.6, 3.8, 2.9, 1.05, "CPU (~5% Load)", "Free for Game Logic", COLORS["modern"], "#ECFDF5")
    draw_arrow(ax_r, 3.3, 8.08, 3.3, 7.18, "1. Direct DMA (7 GB/s)", COLORS["cyan"])
    draw_arrow(ax_r, 3.3, 5.88, 3.3, 4.98, "2. GPU Decompress", COLORS["modern"])
    draw_arrow(ax_r, 3.3, 3.68, 3.3, 2.78, "3. Ready in VRAM", COLORS["modern"])
    ax_r.text(5.0, 0.72, "14-17x faster vs 1C + CPU free + 0 MB RAM copy",
              ha="center", va="center", color=COLORS["modern"], fontsize=10, fontweight="bold")

    out = os.path.join(OUT_DIR, "architecture.png")
    fig.savefig(out, dpi=150, facecolor=COLORS["bg"])
    plt.close(fig)
    print("  [OK] architecture.png saved")


def export_json(proto, rows):
    """Write prototype metrics and timing benchmarks to src/assets/benchmark_results.json."""
    payload = {
        "specs": {
            "nvme_gbps": NVME_GBPS,
            "pcie_gbps": PCIE_GBPS,
            "cpu_1c_mbps": CPU_1C_MBPS,
            "cpu_4c_mbps": CPU_4C_MBPS,
            "gpu_gbps": GPU_GBPS,
            "compression_ratio": COMP_RATIO,
            "dma_meta_ms": DMA_META_MS,
            "chunk_bytes": CHUNK_BYTES,
        },
        "live_prototype": proto,
        "benchmarks": rows,
    }
    json_path = os.path.join(OUT_DIR, "benchmark_results.json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2)
    print("  [OK] benchmark_results.json saved")


if __name__ == "__main__":
    print("=" * 78)
    print("  DMA Pipeline Simulation (COA Mini Project)")
    print("=" * 78)
    print("\n[1/3] Running live byte-level prototype (8 MB file split into 64 KB chunks)...")
    proto = run_live_prototype(8)
    print(f"  Payload: {proto['asset_size_mb']} MB -> Compressed: {proto['compressed_bytes']/1024:.1f} KB "
          f"(Ratio: {proto['actual_compression_ratio']}x, Blocks: {proto['total_blocks']} x {proto['block_size_kb']} KB)")
    print(f"  SHA-256 Match Verified: {proto['bit_exact_verified']} ({proto['original_sha256'][:16]}...)")
    print(f"  Host RAM Traffic: Traditional = {proto['dram_trad_mb']} MB vs Modern = {proto['dram_mod_kb']} KB")
    print(f"  Note: Live prototype uses zlib ({proto['actual_compression_ratio']}x); hardware model below uses {COMP_RATIO}x GDeflate.")

    print("\n[2/3] Running timing benchmarks (16 MB to 1024 MB)...")
    rows = run_benchmark_suite()

    print("\n[3/3] Saving JSON and light-mode charts to src/assets/...")
    export_json(proto, rows)
    plot_charts(rows)
    plot_architecture()
    print("\nDone! Check src/assets/ for updated charts and JSON.")
