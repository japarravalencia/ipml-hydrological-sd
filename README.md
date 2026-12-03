# IPML + System Dynamics: Traceable Hydrological Modelling & Delay-Trap Mitigation

Reproducibility archive and interactive simulator for the manuscript submitted to **Environmental Modelling & Software (Elsevier)**.

## Authors & Affiliations
- **Jorge Andrick Parra Valencia** (Corresponding Author, `japarra@unab.edu.co`) — Faculty of Engineering, Universidad Autónoma de Bucaramanga (UNAB), Bucaramanga, Colombia
- **José Daniel Barreto** — Faculty of Engineering, Universidad Autónoma de Bucaramanga (UNAB), Bucaramanga, Colombia
- **Juan Carlos Riatiga Peña** — Faculty of Engineering, Universidad Autónoma de Bucaramanga (UNAB), Bucaramanga, Colombia
- **Beatriz Eugenia Marín Ospina** — Faculty of Engineering, Institución Universitaria Antonio José Camacho (UNICAMACHO), Cali, Colombia

## Repository Contents
- `docs/index.html` — Interactive HTML5/JS RK4 Web Simulator (enable GitHub Pages on `/docs`).
- `model/Agua_PLMDS_calibrado.stmx` — Calibrated 4-stock, 12-flow STELLA Architect XMILE 1.0 model (132 months, RK4).
- `data/serie_sd_ipml_132m.csv` — Calibrated 132-month simulation and LTM benchmark dataset.
- `src/generar_paper_ipml_q1_metis.py` — Full verification suite (Barlas, RK4, LTM, Sobol N=256, Theil Reality Check).
- `CITATION.cff` & `.zenodo.json` — Archival citation metadata for automatic Zenodo DOI minting.

## Quick Verification
```bash
python src/generar_paper_ipml_q1_metis.py --auto-test
```
