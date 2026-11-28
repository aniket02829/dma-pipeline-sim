# GPU-Accelerated DMA Pipeline (COA Mini Project)

Compares traditional CPU decompression (`SSD -> DMA -> RAM -> CPU -> PCIe -> GPU VRAM`) against modern GPU-accelerated DirectStorage (`SSD -> Direct DMA -> GPU VRAM -> GPU Shaders`).

## GitHub Access & Live Links

- **Live Website (GitHub Pages):** https://aniket02829.github.io/dma-pipeline-sim/
- **GitHub Repository:** https://github.com/aniket02829/dma-pipeline-sim

## Quick Open (Double-Click Any Deliverable)

- `DMA_Pipeline_Website.html` - Interactive 3-tab simulator (Simulator, How It Works & Test, Benchmarks & Viva Notes) with Light/Dark theme toggle
- `DMA_Pipeline_Presentation.pptx` - 10-slide presentation deck with speaker notes on every slide
- `DMA_Pipeline_Report.docx` - Full 10-to-15-page Word report (10 chapters, worked math, charts, 10 Viva Q&A)
- `Run_Python_Prototype.bat` - Double-click launcher for `src/simulation.py`
- `Deploy_To_GitHub.bat` - Double-click token uploader to publish `DMA_Pipeline_Website.html` on GitHub Pages (`index.html`)

## Source & Assets (`src/`)

- `src/simulation.py` - 8 MB SHA-256 verified Python prototype (`2.72x` zlib compression), timing benchmarks (`3.3x` GDeflate model, `16 MB` to `1 GB`), and chart generator
- `src/deploy_github.py` - Python GitHub REST API deployer (creates repo, uploads `index.html`, turns on GitHub Pages with a Personal Access Token)
- `src/assets/` - Generated charts (`architecture.png`, `benchmark_results.png`) and `benchmark_results.json`
- `src/generators/` - Document build scripts (`generate_ppt.py`, `generate_report.py`)

## Regenerate Everything

```powershell
python src\simulation.py
python src\generators\generate_ppt.py
python src\generators\generate_report.py
```
