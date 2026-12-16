# Fast Kinetics Evaluator 1.0.0
[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.25266193.svg)](https://doi.org/10.5281/zenodo.25266193)

**Fast Kinetics Evaluator** is a standalone desktop scientific software tool designed to reconstruct and evaluate kinetic trajectories from **full emission spectra recorded sequentially over time** (cyclic spectral scans, e.g., on Edinburgh Instruments FLS980 or compatible spectrometers). Unlike conventional single-wavelength kinetic tools, it extracts kinetic time courses by averaging emission intensities within a user-defined spectral window $[\lambda_{\text{center}} - \text{HW}, \lambda_{\text{center}} + \text{HW}]$, enabling simultaneous spectral quality control, peak-shift detection, statistical outlier filtering, non-linear curve fitting, and publication-grade export.

---

## Key Features

- **Flexible Batch Import & Multi-Token Natural Sorting:**
  - Pre-import preview dialog to verify column delimiters (`,`, `;`, `\t`, space, or custom), European decimal commas (`485,5` $\rightarrow$ `485.5`), and column header filtering (`Starts with prefix`, `Contains text`, `Numeric / Numbered only`, or `All numeric columns`).
  - Multi-number natural sorting splits headers into alternating text and numeric tokens so cycle labels like `Em1 1, Em1 2, ..., Em1 10` or `run1, run1.5, run2, run10` are ordered chronologically rather than lexicographically.
- **Spectral-to-Kinetic Reconstruction & Dual-Plot QC:**
  - Reconstructs kinetic trajectories directly from full time-sequenced emission spectra by integrating/averaging counts across a configurable target wavelength window $[\lambda_{\text{center}} - \text{HW}, \lambda_{\text{center}} + \text{HW}]$.
  - Synchronized Matplotlib viewer displaying the full emission spectra per cycle (top, color-mapped with `viridis` or isolated individually) alongside the derived kinetic trajectories (bottom) in three modes: **Normalised (0–1)**, **Raw Mean (counts)**, and **Raw - $I_0$ (counts)**.
  - Automated emission peak ($\lambda_{\max}$) tracking per cycle with visual and tabular `PEAK SHIFT` warnings whenever $\lambda_{\max}$ drifts outside the target evaluation window—catching spectral artifacts that single-wavelength detectors would miss.
  - Interactive outlier toggling directly via plot clicks or double-clicking rows in the cycle inspection table.
- **Two-Stage Robust Outlier Pre-Filtering (`soft_l1` + MAD):**
  - Automatically detects transient instrumental spikes or drops (e.g., xenon lamp flicker, micro-bubbles) by fitting a robust `soft_l1` non-linear pre-fit and applying a scale-normalized Median Absolute Deviation ($\sigma_{\text{MAD}} = 1.4826 \times \text{MAD}$) cutoff with a 3% peak-to-peak amplitude floor.
- **Dedicated Kinetic Curve Fitting Studio:**
  - Bounded Trust-Region Reflective non-linear least-squares regression (`scipy.optimize.curve_fit`) with data-driven initial parameter guesses, optional fitting time windows $[t_{\min}, t_{\max}]$, parameter locking (`Fix I0` / `Fix Isat`), asymptotic standard errors, and residual diagnostic plots.
  - Built-in models:
    1. **Boltzmann Sigmoid (Origin):** $y = \frac{I_0 - I_{\text{sat}}}{1 + \exp\left(\frac{t - t_{50}}{dt}\right)} + I_{\text{sat}}$
    2. **4-Parameter Power-Law Logistic:** $y = \frac{I_0 - I_{\text{sat}}}{1 + (t / t_{50})^p} + I_{\text{sat}}$
    3. **Boltzmann + Linear Drift:** $y = \frac{(I_0 + m_0 t) - (I_{\text{sat}} + m_{\text{sat}} t)}{1 + \exp\left(\frac{t - t_{50}}{dt}\right)} + (I_{\text{sat}} + m_{\text{sat}} t)$
    4. **Single Exponential (No Lag):** $y = I_0 + A \left(1 - e^{-k t}\right)$
    5. **Double Exponential (2-Phase):** $y = I_0 + A_1\left(1 - e^{-k_1 t}\right) + A_2\left(1 - e^{-k_2 t}\right)$
  - Automatically computes derived kinetic descriptors ($t_{50}$ half-time and tangent lag time $t_{\text{lag}}$).
- **Live-Formula Excel & Publication Code Export:**
  - Generates non-overwriting output folders containing individual sample workbooks (`<Sample>_evaluated.xlsx`) with live Excel formulas (`MAX`, `INDEX/MATCH`, `SUMIFS/COUNTIFS`, `AVERAGE`, `STDEV.S`), conditional formatting, and embedded scatter charts.
  - Generates a consolidated `Fast_Kinetics_ORIGIN_Master.xlsx` workbook formatted with paired `Time | Sample` columns for direct copy-paste into OriginPro, alongside a cross-sample QC summary and fit parameter table.
  - Exports standalone, editable **Python Matplotlib (`.py`)** scripts and **LaTeX PGFPlots (`.tex`)** source files with embedded data arrays, colors, and fit curves.

---

## Installation & Usage

### Running Without Installation (Browser / Standalone Executable)

- **In Your Browser via GitHub Codespaces (No Local Setup):**
  Launch a cloud-based Linux desktop environment directly from GitHub with Python and all dependencies pre-installed:

  [![Open in GitHub Codespaces](https://github.com/codespaces/badge.svg)](https://codespaces.new/burney87/fast-kinetics-evaluator)

  1. Click the badge above (or **Code -> Codespaces -> Create codespace on main**).
  2. Wait ~2 minutes for the container setup to finish. When the **Desktop (noVNC)** browser tab opens (default password: `vscode`), open a terminal inside the Codespace and run:
     ```bash
     python Fast_Kinetics_Evaluator_1.0.0.py
     ```
  3. Load `sample_data/casein_sucrose40_THT.txt` to test the full workflow immediately.

- **Windows Standalone Executable (`.exe`):**
  Download `Fast_Kinetics_Evaluator_1.0.0.exe` directly from the [Releases](https://github.com/burney87/fast-kinetics-evaluator/releases) page and double-click to run — no Python installation required.

### Direct Install via `pip` (Without Cloning)
```bash
pip install git+[https://github.com/burney87/fast-kinetics-evaluator.git](https://github.com/burney87/fast-kinetics-evaluator.git)
python -m "Fast_Kinetics_Evaluator_1.0.0"
```

### Local Source Setup (Manual Clone)

#### Prerequisites
- Python 3.9 or newer (with `tkinter` enabled, included in standard Windows/macOS Python installers; on Debian/Ubuntu Linux install `python3-tk` if missing).

#### Setup
```bash
git clone [https://github.com/burney87/fast-kinetics-evaluator.git](https://github.com/burney87/fast-kinetics-evaluator.git)
cd fast-kinetics-evaluator
pip install -r requirements.txt
```

#### Running the Application
```bash
python Fast_Kinetics_Evaluator_1.0.0.py
```
Click any circular **`i`** icon in a panel title or the **`Software Overview`** button in the top bar to open the built-in interactive User Manual. A full illustrated PDF guide is also included (`Fast_Kinetics_Evaluator_1_0_0_User_Manual.pdf`).

---

## Author, Support & Extending File Formats

- **Developer & Author:** Barnabás Bőcskei-Antal
- **Contact E-mail:** `babarnabas87@gmail.com`
- **Required E-mail Subject:** `fast_kinetics_evaluator`

If you encounter a bug or would like to add support for raw output formats from additional spectrofluorometers or spectrophotometers, please send an e-mail with the exact subject line above and attach a sample raw instrument output file.

---

## License

This project is licensed under the MIT License — see the [LICENSE](LICENSE) file for details.

---

## Sample Data

An example dataset (`sample_data/casein_sucrose40_THT.txt`) is included in the repository so you can immediately test the batch import, spectral quality control, outlier filtering, and kinetic curve fitting workflow.

---

## How to Cite

If you use **Fast Kinetics Evaluator** in your research or publications, please cite both the software release (via its Zenodo DOI) and the associated research article once published. You can also use GitHub's built-in **"Cite this repository"** button on the right sidebar, which reads directly from `CITATION.cff`.

### BibTeX (Software)
```bibtex
@software{Bocskei_Antal_Fast_Kinetics_Evaluator_2026,
  author       = {Bőcskei-Antal, Barnabás},
  title        = {{Fast Kinetics Evaluator}},
  version      = {1.0.0},
  year         = {2026},
  publisher    = {Zenodo},
  doi          = {10.5281/zenodo.25266194},
  url          = {[https://github.com/burney87/fast-kinetics-evaluator](https://github.com/burney87/fast-kinetics-evaluator)}
}
```

*(Note: The Zenodo DOI and the citation for the primary reference article will be updated here and in `CITATION.cff` upon publication.)*
