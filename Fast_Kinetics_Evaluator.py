import os, pathlib
os.environ["MPLCONFIGDIR"] = str(pathlib.Path.home() / ".matplotlib")

import os
import re
import sys
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import numpy as np
from scipy.optimize import curve_fit, least_squares
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.formatting.rule import CellIsRule

import matplotlib
matplotlib.use("TkAgg")
from matplotlib.figure import Figure
from matplotlib.gridspec import GridSpec
from matplotlib.collections import LineCollection
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk


APP_TITLE = "Fast Kinetics Evaluator 1.0.1"


def get_viridis_cmap():
    if hasattr(matplotlib, "colormaps"):
        return matplotlib.colormaps["viridis"]
    return matplotlib.cm.get_cmap("viridis")


# =============================================================================
# BUILT-IN USER MANUAL DATABASE & DISCRETE INFO BUTTON WIDGET
# =============================================================================

MANUAL_SECTIONS = {
    "overview": {
        "title": "1. Application Overview & Core Workflow",
        "subtitle": "General architecture and end-to-end data processing pipeline",
        "blocks": [
            ("heading", "Overview"),
            ("body", (
                "Fast Kinetics Evaluator 1.0.1 is a standalone desktop scientific software tool engineered for "
                "rapid, batch-capable evaluation, quality control, outlier filtering, non-linear kinetic curve "
                "fitting, and publication-grade export of time-resolved fluorescence spectroscopy datasets "
                "(such as Thioflavin-T [ThT] amyloid fibrillization assays or cyclic emission scans)."
            )),
            ("heading", "Workspace Architecture"),
            ("bullet", ("Panel 1 (Evaluation & Column Parsing Parameters)", "Global time step, spectral integration window, and column filtering rules.")),
            ("bullet", ("Panel 2 (Input Files)", "Multi-file queue manager with multi-curve overlay selection and per-file fit status.")),
            ("bullet", ("Panel 3 (Cycle Points & Spectrum Selector)", "Cycle-by-cycle inspection table, spectral peak-shift QC, manual point toggling, and automated robust MAD outlier filtering.")),
            ("bullet", ("Panel 4 (Full Spectrum & Kinetic Curve Preview)", "Synchronized dual-panel Matplotlib canvas showing raw emission spectra (top) and time-course kinetics (bottom), plus direct access to the Kinetic Curve Fitting Studio and editable figure code exporters.")),
            ("bullet", ("Panel 5 (Export Destination & Excel Generation)", "Automated generation of formula-driven individual Excel workbooks and an OriginPro-ready master workbook.")),
        ],
    },
    "panel1": {
        "title": "2. Panel 1: Evaluation & Column Parsing Parameters",
        "subtitle": "Top bar controlling spectral integration windows and column extraction rules",
        "blocks": [
            ("body", (
                "Located along the top bar of the main window, Panel 1 controls how raw spectral columns are "
                "extracted and integrated across all loaded files. Pressing Enter or moving focus out of any "
                "numeric field automatically updates all plots and derived values."
            )),
            ("heading", "Controls & Behavior"),
            ("bullet", ("Time Step (min)", "Numeric input (default: 15.0). Defines the elapsed time interval between consecutive measurement cycles (t_i = i × Δt starting at t = 0.0 min for the first valid cycle).")),
            ("bullet", ("Center Wavelength (nm)", "Numeric input (default: 485.0). Defines the central emission wavelength used for intensity integration and spectral peak-shift quality control.")),
            ("bullet", ("Half-Width (+/- nm)", "Numeric input (default: 10.0). Defines the symmetric spectral integration window [Center - Half-Width, Center + Half-Width] (e.g., 475.0–495.0 nm). Mean intensity across all wavelengths inside this window is calculated for each cycle.")),
            ("bullet", ("Column Filter (Dropdown)", (
                "Selects how data columns are filtered during file import:\n"
                "  • Starts with prefix: Keeps columns whose header starts with the specified prefix (e.g., Em).\n"
                "  • Contains text: Keeps columns containing the specified substring anywhere in the header.\n"
                "  • Numeric / Numbered only: Keeps purely numeric headers or time-stamped headers (e.g., 1, 1.5, 15 min, #2).\n"
                "  • All numeric columns: Imports every valid numeric data column without header filtering."
            ))),
            ("bullet", ("Prefix / Text Input", "Text field (default: Em) active when 'Starts with prefix' or 'Contains text' is selected. Case-sensitive.")),
            ("bullet", ("Preview on Add (Checkbox)", "When checked (default), adding new files opens the Step 1: File Import Settings & Column Preview dialog before parsing so you can verify delimiters, decimal formats, and column sorting.")),
            ("bullet", ("Re-parse Loaded Files (Button)", "Re-reads all currently queued files from disk using the active Column Filter, separator, and sorting rules while preserving valid dropped-point indices.")),
        ],
    },
    "import_preview": {
        "title": "3. Step 1: File Import Settings & Column Preview Dialog",
        "subtitle": "Pre-import delimiter verification, decimal comma conversion, and natural sorting",
        "blocks": [
            ("body", (
                "Triggered automatically when clicking '+ Add Files...' (if Preview on Add is enabled) or on "
                "demand via 'Preview / Re-import...'. It prevents delimiter mismatches and verifies multi-number "
                "natural sorting before data enters the workspace."
            )),
            ("heading", "Dialog Controls & Tabs"),
            ("bullet", ("Preview File (Dropdown)", "Switches between all queued files to inspect their headers and raw numeric rows prior to import.")),
            ("bullet", ("Column Separator", "Presets for Comma (,), Semicolon (;), Tab (\\t), Space ( ), or Custom single/multi-character delimiter.")),
            ("bullet", ("Decimal comma in numbers", "Checkbox converting European decimal commas (e.g., 485,5) to floating-point dots (485.5) during parsing.")),
            ("bullet", ("Filter Mode & Prefix/Text", "Live synchronized filter controls allowing immediate inspection of which columns are included or excluded.")),
            ("bullet", ("Update Preview (Button)", "Refreshes both preview tabs immediately after changing custom separator or filter text.")),
            ("bullet", ("Multi-number natural sort", "Checkbox enabling full multi-token natural sorting. Splits headers into text and numeric chunks (integers and decimals) so sequences such as Em1 1, Em1 2, ..., Em1 10, Em1 20 or run1, run1.5, run2, run10 are ordered numerically rather than lexicographically.")),
            ("bullet", ("Data Table Preview (Tab 1)", "Displays metadata header rows (grey background) and the first 35 numeric wavelength/intensity rows (white background) in their final filtered and sorted order.")),
            ("bullet", ("Column Header Mapping (Tab 2)", "Lists every detected column header alongside its extracted numeric sequence and import status (green = INCLUDED (Order #N), orange = Excluded by filter).")),
            ("bullet", ("Confirm & Import File(s) / Cancel", "Applies the verified settings and loads all selected files into Panel 2, or aborts the import.")),
        ],
    },
    "panel2": {
        "title": "4. Panel 2: Input Files & Multi-Curve Overlay Manager",
        "subtitle": "Queue management, ordering, and multi-sample trajectory overlay",
        "blocks": [
            ("body", (
                "Panel 2 manages the list of loaded measurement files. Supporting Ctrl+Click and Shift+Click "
                "multi-selection, it enables simultaneous overlay comparison of multiple kinetic trajectories on the "
                "bottom plot of Panel 4 while keeping the top spectrum plot and Panel 3 focused on the active file."
            )),
            ("heading", "Buttons & File Queue Columns"),
            ("bullet", ("+ Add Files... (Button)", "Opens a standard file browser (*.txt, *.csv, *.*) allowing selection of multiple files from any directory. Duplicate file paths are automatically skipped.")),
            ("bullet", ("Preview / Re-import... (Button)", "Opens the File Import Preview dialog for the currently active file so you can adjust its separator, decimal format, or column filter and reload it.")),
            ("bullet", ("Remove (Button)", "Removes all currently selected file(s) from the queue.")),
            ("bullet", ("Clear (Button)", "Removes all files from the queue and resets all tables and plots.")),
            ("bullet", ("Select All (Plot All) (Button)", "Highlights every file in the queue simultaneously, rendering all kinetic curves overlaid on the Panel 4 kinetic plot.")),
            ("bullet", ("Active Only (Button)", "Collapses multi-selection down to the single active file.")),
            ("bullet", ("↑ ↓ (Move Buttons)", "Reorders a single selected file up or down in the queue (controlling curve color assignment and column order in the Origin Master Excel export).")),
            ("bullet", ("File Table Columns", (
                "• Sample / File: Base filename without extension.\n"
                "  • Folder: Immediate parent folder name.\n"
                "  • Cycles: Kept cycles / Total valid cycles (e.g., 48/50).\n"
                "  • Drop: Number of dropped outlier cycles.\n"
                "  • Fit R2: Coefficient of determination (R²) of the active fit, Err if fitting failed, or - if unfitted."
            ))),
        ],
    },
    "panel3": {
        "title": "5. Panel 3: Cycle Points, Spectral QC & Outlier Filtering",
        "subtitle": "Cycle-by-cycle inspection, peak-shift warnings, and automated soft_l1 + MAD outlier removal",
        "blocks": [
            ("body", (
                "Panel 3 displays every measurement cycle of the currently active file. It provides both manual "
                "cycle inspection/exclusion and automated robust statistical outlier removal."
            )),
            ("heading", "Controls & Color-Coded QC Table"),
            ("bullet", ("Drop / Restore Selected (Button)", "Toggles the status of all highlighted rows in the cycle table between active (included in calculations and fitting) and DROPPED (excluded from normalization, fitting, and Excel export). Double-clicking a row performs the same toggle.")),
            ("bullet", ("Restore All (Button)", "Clears all dropped outlier flags for the active file, restoring 100% of cycles.")),
            ("bullet", ("Clear Sel. (Button)", "Deselects any highlighted cycle row and switches the top spectrum panel back to displaying the full viridis-colored spectrum series.")),
            ("bullet", ("MAD × σ (Numeric Input)", "Sets the Median Absolute Deviation multiplier threshold (default: 3.5) for automated outlier detection.")),
            ("bullet", ("Auto-Filter (Current) (Button)", "Runs robust non-linear pre-fitting (scipy.optimize.least_squares with loss='soft_l1') on the active file's raw mean intensity curve, computes residuals, and flags points exceeding max(threshold × 1.4826 × MAD, 3% of curve amplitude) as DROPPED.")),
            ("bullet", ("Auto-Filter All (Button)", "Executes the robust soft_l1 + MAD outlier detection algorithm across every loaded file in batch mode and displays a summary report.")),
            ("bullet", ("Cycle Table & Row Color Codes", (
                "Displays # (1-based index), Cycle (header label), Time (min), Raw Mean, Lambda_max, and Status:\n"
                "  • White (OK): Valid cycle with peak emission inside the target wavelength window.\n"
                "  • Yellow (PEAK SHIFT): Valid cycle whose emission maximum (λ_max) shifted outside [Center - Half-Width, Center + Half-Width].\n"
                "  • Red (DROPPED): Excluded outlier point."
            ))),
        ],
    },
    "panel4": {
        "title": "6. Panel 4: Interactive Dual-Plot Canvas & Quick Controls",
        "subtitle": "Synchronized emission spectra (top), kinetic trajectories (bottom), and script exporters",
        "blocks": [
            ("body", (
                "Panel 4 renders two synchronized Matplotlib subplots equipped with a standard interactive navigation "
                "toolbar (Home, Back/Forward, Pan, Zoom, Subplot Config, Save Image) at the bottom."
            )),
            ("heading", "Controls & Subplots"),
            ("bullet", ("Series (Dropdown)", (
                "Selects the vertical axis transformation applied to the kinetic plot and curve fitting:\n"
                "  • Normalised (0-1): (I(t) - I0) / max(I - I0) using the first kept cycle as I0.\n"
                "  • Raw Mean (counts): Unnormalized mean fluorescence intensity inside the wavelength window.\n"
                "  • Raw - I0 (counts): Baseline-subtracted fluorescence intensity I(t) - I0."
            ))),
            ("bullet", ("# (Checkbox)", "Displays 1-based cycle index numbers directly above each data point on the kinetic plot.")),
            ("bullet", ("Fits (Checkbox)", "Toggles display of fitted kinetic curves overlaid on top of measured data points.")),
            ("bullet", ("All Spectra (Checkbox)", "Controls the top spectrum subplot when a single cycle row is selected in Panel 3: when checked, all other cycles remain visible in light grey behind the highlighted orange spectrum; when unchecked, only the single selected spectrum is drawn.")),
            ("bullet", ("Export (.py/.tex) (Button)", "Opens a save dialog to export the currently displayed kinetic plot (including overlaid curves, fits, colors, and markers) as a standalone editable Python Matplotlib script (.py) and/or a publication-ready LaTeX PGFPlots file (.tex).")),
            ("bullet", ("Fit Studio... (Button)", "Opens the dedicated Kinetic Curve Fitting Studio window.")),
            ("bullet", ("Top Subplot (Emission Spectra)", "Plots intensity vs. wavelength (nm), shading the active evaluation window in light blue-grey. When no specific cycle is selected, spectra are color-mapped chronologically using the viridis colormap. Selecting a row in Panel 3 highlights that cycle's spectrum in orange and marks its λ_max.")),
            ("bullet", ("Bottom Subplot (Kinetic Curve)", "Plots fluorescence vs. time (min). In single-file mode, left-clicking directly on any data point toggles its DROPPED/OK status in real time (when Pan/Zoom tools are inactive).")),
        ],
    },
    "fit_studio_sample": {
        "title": "7.1 Fit Studio: Active Sample & Plot Mode",
        "subtitle": "Sample selection and single-curve vs. multi-curve overlay toggle",
        "blocks": [
            ("body", (
                "Controls which loaded measurement file is inspected in the parameter table and residual "
                "diagnostic plot, and switches between single-curve inspection and full dataset overlay."
            )),
            ("heading", "Controls"),
            ("bullet", ("Active Sample (Dropdown)", "Selects the active file whose fitted parameters, standard errors, and residuals are displayed in Panel 5 and the bottom residual subplot.")),
            ("bullet", ("Overlay all loaded curves & fits on main plot (Checkbox)", "When unchecked, the top plot shows only the active sample (and any active fitting window). When checked, all loaded files and their valid fits are overlaid simultaneously.")),
        ],
    },
    "fit_studio_model": {
        "title": "7.2 Fit Studio: Target Series & Kinetic Model",
        "subtitle": "Vertical axis transformation and non-linear kinetic equations",
        "blocks": [
            ("body", (
                "Defines the fluorescence data transformation to be fitted and selects one of the five "
                "built-in non-linear kinetic equations."
            )),
            ("heading", "Controls & Equations"),
            ("bullet", ("Target Data Series (Dropdown)", "Synchronized selector for Normalised (0-1), Raw Mean (counts), or Raw - I0 (counts). Switching series automatically updates default I0/Isat constraint values.")),
            ("bullet", ("Fitting Function (Dropdown)", "Selects the mathematical model: Boltzmann Sigmoid (Origin), 4-Param Power-Law Logistic, Boltzmann + Linear Drift, Single Exponential (No Lag), Double Exponential (2-Phase), or None.")),
            ("bullet", ("ℹ Info / Equation (Button)", "Opens the Kinetic Fitting Functions Guide popup displaying rendered LaTeX equations, characteristic curve geometry, parameter definitions, and biophysical application notes.")),
        ],
    },
    "fit_studio_window": {
        "title": "7.3 Fit Studio: Optional Fitting Time Window",
        "subtitle": "Restricting non-linear regression to a specific time interval",
        "blocks": [
            ("body", (
                "Allows you to exclude early artifacts or late post-plateau drift/flocculation from the "
                "least-squares optimization without permanently dropping data points."
            )),
            ("heading", "Controls"),
            ("bullet", ("Restrict fit to time interval (min) (Checkbox)", "Enables time-window filtering during curve fitting and shades the active interval in light blue-grey on the plots.")),
            ("bullet", ("Start (t_min) / End (t_max)", "Lower and upper time bounds (in minutes) used for parameter optimization. At least 4 kept points must fall inside [t_min, t_max].")),
        ],
    },
    "fit_studio_constraints": {
        "title": "7.4 Fit Studio: Parameter Constraints (Fix I0 / Isat)",
        "subtitle": "Locking baseline and saturation asymptotes during optimization",
        "blocks": [
            ("body", (
                "Locks the baseline intercept (I0) and/or plateau asymptote (Isat) to user-defined constants "
                "while optimizing the remaining free parameters."
            )),
            ("heading", "Controls"),
            ("bullet", ("Fix I0 = (Checkbox & Input)", "Fixes the initial baseline intensity I0 (e.g., 0.0 on normalised or baseline-subtracted curves). Available for all 5 kinetic models.")),
            ("bullet", ("Fix Isat = (Checkbox & Input)", "Fixes the upper saturation plateau Isat (e.g., 1.0 on normalised curves). Available for Boltzmann Sigmoid, 4-Param Power-Law Logistic, and Boltzmann + Linear Drift.")),
        ],
    },
    "fit_studio_params": {
        "title": "7.5 Fit Studio: Active Sample Fit Parameters & Batch Execution",
        "subtitle": "Best-fit values, asymptotic standard errors, derived descriptors, and code export",
        "blocks": [
            ("body", (
                "Executes single or batch non-linear least-squares fitting (scipy.optimize.curve_fit) and "
                "tabulates the converged parameters for the active sample."
            )),
            ("heading", "Action Buttons & Parameter Table"),
            ("bullet", ("Fit Current Curve (Button)", "Fits only the currently selected Active Sample using the active model, time window, and fixed parameter constraints.")),
            ("bullet", ("Fit All Loaded Files (Button)", "Batch-fits every file in the queue using the current settings and updates the Fit R2 column in the main window.")),
            ("bullet", ("Export Plot as Editable Python (.py) / LaTeX (.tex)", "Exports either the active single curve or the multi-curve overlay directly into standalone editable figure scripts.")),
            ("bullet", ("Parameter Table", "Displays the model name, R², best-fit parameter values ± asymptotic standard errors (or [FIXED]), and derived kinetic descriptors (half-time t50 and tangent lag time t_lag).")),
        ],
    },
    "fit_studio_plot": {
        "title": "7.6 Fit Studio: Fitted Curve & Residual Diagnostics",
        "subtitle": "Visualizing model fit quality and systematic residual structure",
        "blocks": [
            ("body", (
                "Displays a two-panel synchronized Matplotlib figure with an interactive navigation toolbar "
                "(Zoom, Pan, Home, Save Image) at the bottom."
            )),
            ("heading", "Subplots"),
            ("bullet", ("Top Subplot (Measured Data & Fit)", "Plots measured data points alongside the smooth fitted curve (or all loaded curves and fits when Overlay mode is active).")),
            ("bullet", ("Bottom Subplot (Residuals: Measured − Fitted)", "Plots the difference (y_measured − y_fitted) across the fitted time domain around the dashed zero line to reveal systematic deviations or drift.")),
        ],
    },
    "panel5": {
        "title": "8. Panel 5: Export Destination & Excel Workbook Structure",
        "subtitle": "Live-formula individual workbooks and consolidated OriginPro-ready master export",
        "blocks": [
            ("body", (
                "Panel 5 generates comprehensive, live-formula Excel workbooks (.xlsx) inside a uniquely numbered "
                "subfolder (never overwriting previous exports)."
            )),
            ("heading", "Export Controls"),
            ("bullet", ("Choose Save Folder... (Button)", "Selects the parent directory where the output subfolder will be created (defaults to the directory of the first imported file).")),
            ("bullet", ("Subfolder Name (Input)", "Base folder name (default: Evaluated_Excel). If the folder already exists, _2, _3, etc. is appended automatically.")),
            ("bullet", ("EVALUATE & EXPORT ALL TO EXCEL", "Exports one individual workbook (<filename>_evaluated.xlsx) per file plus one consolidated multi-sample workbook (Fast_Kinetics_ORIGIN_Master.xlsx).")),
            ("heading", "8.1 Generated Excel Workbooks & Sheets"),
            ("bullet", ("A. Individual File Workbook (<Sample>_evaluated.xlsx)", (
                "• 1_Spectra_LambdaMax: Full wavelength × cycle intensity matrix with dynamic Excel formulas (MAX, INDEX/MATCH, AVERAGE, STDEV.S) computing per-cycle λ_max and highlighting peak shifts outside the target window via conditional formatting.\n"
                "  • 2_Kinetics: Live SUMIFS/COUNTIFS formulas computing Raw Mean, Baseline-Subtracted (I - I0), Normalised (0-1), and Fitted curves, accompanied by fitted parameter tables and three embedded Excel scatter charts.\n"
                "  • 3_Metadata: Instrument metadata headers, source file path, applied column filter rule, excluded headers, and exact details of every dropped outlier point."
            ))),
            ("bullet", ("B. OriginPro Master Workbook (Fast_Kinetics_ORIGIN_Master.xlsx)", (
                "• Origin_Normalised, Origin_Raw_Minus_I0, Origin_Raw_Mean: Paired X/Y columns (Time [min] vs. Sample) formatted for direct copy-paste into OriginPro, each with an embedded multi-series comparison scatter chart.\n"
                "  • QC_LambdaMax_Summary: Cross-sample quality control table reporting valid cycles, skipped columns, dropped outliers, mean/SD/min/max λ_max, and automated pass/warning status.\n"
                "  • Origin_Fitted_Curves & Fit_Parameters_Summary: Generated whenever at least one curve is fitted, providing paired X/Y fitted trajectories and a unified parameter comparison table (R², t50, t_lag, and all model parameters ± SE)."
            ))),
        ],
    },
}


class ManualInfoDialog(tk.Toplevel):
    """Context-sensitive User Manual popup triggered by the discrete circular 'i' icons."""

    def __init__(self, parent, initial_section_key="overview"):
        super().__init__(parent)
        self.title(f"{APP_TITLE} — Built-In User Manual")
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w = min(840, int(sw * 0.85))
        h = min(640, int(sh * 0.82))
        self.geometry(f"{w}x{h}")
        self.minsize(640, 440)
        self.transient(parent)

        self.section_keys = list(MANUAL_SECTIONS.keys())
        self.section_titles = [MANUAL_SECTIONS[k]["title"] for k in self.section_keys]
        start_key = initial_section_key if initial_section_key in MANUAL_SECTIONS else "overview"

        self.var_topic = tk.StringVar(value=MANUAL_SECTIONS[start_key]["title"])
        self._build_ui()
        self.render_section(start_key)

    def _build_ui(self):
        btn_bar = ttk.Frame(self, padding=(14, 6, 14, 10))
        btn_bar.pack(fill=tk.X, side=tk.BOTTOM)

        btn_close = ttk.Button(btn_bar, text="Close Manual", command=self.destroy, cursor="hand2", style="Primary.TButton")
        btn_close.pack(side=tk.RIGHT)

        top_bar = ttk.Frame(self, padding=(14, 10, 14, 6))
        top_bar.pack(fill=tk.X)

        ttk.Label(
            top_bar,
            text="Manual Section:",
            font=("Segoe UI", 10, "bold"),
            foreground="#1F4E78",
        ).pack(side=tk.LEFT, padx=(0, 8))

        self.cb_topic = ttk.Combobox(
            top_bar,
            textvariable=self.var_topic,
            values=self.section_titles,
            state="readonly",
            font=("Segoe UI", 10),
        )
        self.cb_topic.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.cb_topic.bind("<<ComboboxSelected>>", self._on_topic_changed)

        txt_wrap = ttk.Frame(self, padding=(14, 4, 14, 6))
        txt_wrap.pack(fill=tk.BOTH, expand=True)

        self.txt = tk.Text(
            txt_wrap,
            wrap=tk.WORD,
            bg="#FFFFFF",
            relief=tk.SOLID,
            bd=1,
            padx=16,
            pady=12,
            spacing1=2,
            spacing3=4,
            cursor="arrow",
        )
        sb = ttk.Scrollbar(txt_wrap, orient=tk.VERTICAL, command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        self.txt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        self.txt.tag_configure("doc_title", font=("Segoe UI", 14, "bold"), foreground="#1F4E78", spacing3=2)
        self.txt.tag_configure("doc_sub", font=("Segoe UI", 9, "italic"), foreground="#595959", spacing3=10)
        self.txt.tag_configure("sec_head", font=("Segoe UI", 11, "bold"), foreground="#2F5597", spacing1=10, spacing3=4)
        self.txt.tag_configure("body", font=("Segoe UI", 10), foreground="#1F1F1F", spacing3=6)
        self.txt.tag_configure(
            "bullet_key", font=("Segoe UI", 10, "bold"), foreground="#1F4E78", lmargin1=12, lmargin2=24
        )
        self.txt.tag_configure(
            "bullet_val", font=("Segoe UI", 10), foreground="#222222", lmargin1=12, lmargin2=24, spacing3=5
        )

    def _on_topic_changed(self, _event=None):
        idx = self.cb_topic.current()
        if 0 <= idx < len(self.section_keys):
            self.render_section(self.section_keys[idx])

    def render_section(self, key):
        sec = MANUAL_SECTIONS[key]
        self.txt.configure(state=tk.NORMAL)
        self.txt.delete("1.0", tk.END)

        self.txt.insert(tk.END, f"{sec['title']}\n", "doc_title")
        self.txt.insert(tk.END, f"{sec['subtitle']}\n", "doc_sub")

        for item in sec["blocks"]:
            kind = item[0]
            if kind == "heading":
                self.txt.insert(tk.END, f"{item[1]}\n", "sec_head")
            elif kind == "body":
                self.txt.insert(tk.END, f"{item[1]}\n", "body")
            elif kind == "bullet":
                b_key, b_val = item[1]
                self.txt.insert(tk.END, f"• {b_key}: ", "bullet_key")
                self.txt.insert(tk.END, f"{b_val}\n", "bullet_val")

        self.txt.configure(state=tk.DISABLED)


def create_info_labelframe(parent, title_text, manual_key, extra_btn_spec=None, **kwargs):
    """
    Creates a ttk.LabelFrame whose header embeds a discrete circular 'i' button
    right next to the panel title, opening the corresponding User Manual section.
    """
    lf = ttk.LabelFrame(parent, **kwargs)
    try:
        bg_col = ttk.Style().lookup("TLabelframe", "background") or "#F0F0F0"
    except Exception:
        bg_col = "#F0F0F0"

    hdr = tk.Frame(lf, bg=bg_col)
    lbl = tk.Label(
        hdr,
        text=title_text.strip(),
        font=("Segoe UI", 9, "bold"),
        foreground="#1F4E78",
        bg=bg_col,
    )
    lbl.pack(side=tk.LEFT, padx=(3, 4))

    size = 16
    cv = tk.Canvas(
        hdr,
        width=size,
        height=size,
        bg=bg_col,
        highlightthickness=0,
        cursor="hand2",
    )
    oval = cv.create_oval(1, 1, size - 2, size - 2, fill="#E8EFF7", outline="#5B84B1", width=1.1)
    txt = cv.create_text(size // 2, size // 2, text="i", fill="#1F4E78", font=("Georgia", 8, "bold italic"))
    cv.pack(side=tk.LEFT, padx=(0, 4))

    def _on_enter(_e):
        cv.itemconfig(oval, fill="#2F5597", outline="#1F4E78")
        cv.itemconfig(txt, fill="#FFFFFF")

    def _on_leave(_e):
        cv.itemconfig(oval, fill="#E8EFF7", outline="#5B84B1")
        cv.itemconfig(txt, fill="#1F4E78")

    def _on_click(_e):
        ManualInfoDialog(lf.winfo_toplevel(), manual_key)

    cv.bind("<Enter>", _on_enter)
    cv.bind("<Leave>", _on_leave)
    cv.bind("<Button-1>", _on_click)

    if extra_btn_spec is not None:
        btn_txt, btn_cmd = extra_btn_spec
        b_extra = ttk.Button(hdr, text=btn_txt, command=btn_cmd, cursor="hand2", style="SmallSecondary.TButton")
        b_extra.pack(side=tk.LEFT, padx=(2, 3))

    lf.configure(labelwidget=hdr)
    return lf


# =============================================================================
# KINETIC FITTING MODELS & METADATA REGISTRY
# =============================================================================

def model_boltzmann_origin(t, I0, Isat, t50, dt):
    arg = np.clip((t - t50) / np.maximum(dt, 1e-6), -60.0, 60.0)
    return (I0 - Isat) / (1.0 + np.exp(arg)) + Isat


def model_power_law_logistic(t, I0, Isat, t50, p):
    t_safe = np.maximum(t, 0.0)
    t50_safe = max(t50, 1e-6)
    ratio = np.clip(t_safe / t50_safe, 0.0, 1e6)
    return (I0 - Isat) / (1.0 + np.power(ratio, p)) + Isat


def model_sigmoid_slope(t, I0, m0, Isat, msat, t50, dt):
    arg = np.clip((t - t50) / np.maximum(dt, 1e-6), -60.0, 60.0)
    base = I0 + m0 * t
    plat = Isat + msat * t
    return (base - plat) / (1.0 + np.exp(arg)) + plat


def model_single_exp(t, I0, A, k):
    arg = np.clip(k * t, 0.0, 60.0)
    return I0 + A * (1.0 - np.exp(-arg))


def model_double_exp(t, I0, A1, k1, A2, k2):
    arg1 = np.clip(k1 * t, 0.0, 60.0)
    arg2 = np.clip(k2 * t, 0.0, 60.0)
    return I0 + A1 * (1.0 - np.exp(-arg1)) + A2 * (1.0 - np.exp(-arg2))


FIT_MODELS = {
    "Boltzmann Sigmoid (Origin)": {
        "func": model_boltzmann_origin,
        "param_names": ["I0", "Isat", "t50 (min)", "dt (min)"],
        "fixable_indices": {"I0": 0, "Isat": 1},
        "latex_eq": r"$y = \frac{I_0 - I_{\mathrm{sat}}}{1 + e^{\frac{t - t_{50}}{dt}}} + I_{\mathrm{sat}}$",
        "text_eq": "y = (I0 - Isat) / (1 + exp((t - t50) / dt)) + Isat",
        "param_desc": (
            "• I0: Initial baseline fluorescence intensity (t = 0 state).\n"
            "• Isat: Saturation plateau intensity.\n"
            "• t50 (min): Half-time – incubation time required to reach 50% of total intensity change.\n"
            "• dt (min): Slope factor (time constant). Apparent rate k_app = 1 / dt; t_lag = t50 - 2·dt."
        ),
        "when_to_use": (
            "Ideal for classical, symmetric S-shaped fibril formation curves with a distinct lag phase, "
            "exponential growth phase, and horizontal saturation plateau."
        ),
        "sample_params": [0.05, 1.0, 180.0, 22.0],
        "sample_t": np.linspace(0, 450, 200),
    },
    "4-Param Power-Law Logistic": {
        "func": model_power_law_logistic,
        "param_names": ["I0", "Isat", "t50 (min)", "p"],
        "fixable_indices": {"I0": 0, "Isat": 1},
        "latex_eq": r"$y = \frac{I_0 - I_{\mathrm{sat}}}{1 + \left(\frac{t}{t_{50}}\right)^p} + I_{\mathrm{sat}}$",
        "text_eq": "y = (I0 - Isat) / (1 + (t / t50)^p) + Isat",
        "param_desc": (
            "• I0: Initial fluorescence intensity at t = 0.\n"
            "• Isat: Saturation plateau intensity.\n"
            "• t50 (min): Half-time where y = (I0 + Isat) / 2.\n"
            "• p (dimensionless): Power exponent (Hill coefficient), reflecting cooperativity and steepness."
        ),
        "when_to_use": (
            "Recommended for unified comparison across varying experimental conditions. "
            "Evaluates strictly to I0 at t = 0."
        ),
        "sample_params": [0.02, 1.0, 160.0, 4.2],
        "sample_t": np.linspace(0, 450, 200),
    },
    "Boltzmann + Linear Drift": {
        "func": model_sigmoid_slope,
        "param_names": ["I0", "m0 (1/min)", "Isat", "msat (1/min)", "t50 (min)", "dt (min)"],
        "fixable_indices": {"I0": 0, "Isat": 2},
        "latex_eq": r"$y = \frac{(I_0 + m_0 t) - (I_{\mathrm{sat}} + m_{\mathrm{sat}} t)}{1 + e^{\frac{t - t_{50}}{dt}}} + (I_{\mathrm{sat}} + m_{\mathrm{sat}} t)$",
        "text_eq": "y = ((I0 + m0*t) - (Isat + msat*t)) / (1 + exp((t - t50)/dt)) + (Isat + msat*t)",
        "param_desc": (
            "• I0, Isat: Extrapolated t = 0 intercepts of baseline and plateau.\n"
            "• m0, msat (intensity/min): Linear slopes of baseline and saturation plateau.\n"
            "• t50 (min): Half-time.\n"
            "• dt (min): Slope time constant."
        ),
        "when_to_use": (
            "Use when the baseline or plateau drifts linearly due to bundling, flocculation, or photobleaching."
        ),
        "sample_params": [0.05, 0.0001, 0.92, 0.0003, 180.0, 20.0],
        "sample_t": np.linspace(0, 500, 200),
    },
    "Single Exponential (No Lag)": {
        "func": model_single_exp,
        "param_names": ["I0", "A", "k (1/min)"],
        "fixable_indices": {"I0": 0},
        "latex_eq": r"$y = I_0 + A \left(1 - e^{-k \cdot t}\right)$",
        "text_eq": "y = I0 + A * (1 - exp(-k * t))",
        "param_desc": (
            "• I0: Initial fluorescence intensity at t = 0.\n"
            "• A: Total intensity amplitude (Isat = I0 + A).\n"
            "• k (1/min): First-order apparent rate constant (t50 = ln(2) / k)."
        ),
        "when_to_use": (
            "Designed for lag-free, immediate-onset saturation kinetics (e.g., seeded reactions or high divalent cations)."
        ),
        "sample_params": [35000.0, 50000.0, 0.012],
        "sample_t": np.linspace(0, 600, 200),
    },
    "Double Exponential (2-Phase)": {
        "func": model_double_exp,
        "param_names": ["I0", "A1", "k1 (1/min)", "A2", "k2 (1/min)"],
        "fixable_indices": {"I0": 0},
        "latex_eq": r"$y = I_0 + A_1\left(1 - e^{-k_1 t}\right) + A_2\left(1 - e^{-k_2 t}\right)$",
        "text_eq": "y = I0 + A1*(1 - exp(-k1*t)) + A2*(1 - exp(-k2*t))",
        "param_desc": (
            "• I0: Initial fluorescence intensity at t = 0.\n"
            "• A1, k1 (1/min): Amplitude and rate constant of the rapid initial phase.\n"
            "• A2, k2 (1/min): Amplitude and rate constant of the slower secondary phase."
        ),
        "when_to_use": (
            "Suitable for biphasic, lag-free aggregation kinetics."
        ),
        "sample_params": [35000.0, 38000.0, 0.025, 14000.0, 0.002],
        "sample_t": np.linspace(0, 1000, 200),
    },
}


MULTI_CURVE_COLORS = [
    "#1F4E78", "#C55A11", "#548235", "#7030A0", "#008080",
    "#B8860B", "#C00000", "#2E75B6", "#833C0C", "#333F4F",
]

PGF_MARKERS = ["*", "square*", "triangle*", "diamond*", "pentagon*", "o", "square", "triangle", "diamond", "x"]


def _get_initial_guesses_and_bounds(model_name, t, y):
    y_min = float(np.min(y))
    y_max = float(np.max(y))
    y_span = max(y_max - y_min, 1e-6)
    t_min = float(np.min(t))
    t_max = float(np.max(t))
    t_span = max(t_max - t_min, 1.0)

    y_half = y_min + 0.5 * y_span
    t50_guess = float(t[np.argmin(np.abs(y - y_half))])
    t50_guess = float(np.clip(t50_guess, t_min + 0.05 * t_span, t_max - 0.05 * t_span))

    if model_name == "Boltzmann Sigmoid (Origin)":
        p0_all = [y[0], y_max, t50_guess, max(t_span / 12.0, 0.5)]
        low_all = [-np.inf, -np.inf, 0.0, 1e-4]
        up_all = [np.inf, np.inf, max(t_max * 2.5, 10.0), t_span * 5.0]
    elif model_name == "4-Param Power-Law Logistic":
        p0_all = [y[0], y_max, max(t50_guess, 1.0), 3.0]
        low_all = [-np.inf, -np.inf, 1e-3, 0.1]
        up_all = [np.inf, np.inf, max(t_max * 3.0, 10.0), 50.0]
    elif model_name == "Boltzmann + Linear Drift":
        p0_all = [y[0], 0.0, y_max, 0.0, t50_guess, max(t_span / 12.0, 0.5)]
        low_all = [-np.inf, -np.inf, -np.inf, -np.inf, 0.0, 1e-4]
        up_all = [np.inf, np.inf, np.inf, np.inf, max(t_max * 2.5, 10.0), t_span * 5.0]
    elif model_name == "Single Exponential (No Lag)":
        k_guess = 1.0 / max(t50_guess, 1.0)
        p0_all = [y[0], y_span, k_guess]
        low_all = [-np.inf, -np.inf, 1e-7]
        up_all = [np.inf, np.inf, 100.0]
    elif model_name == "Double Exponential (2-Phase)":
        k_fast = 3.0 / max(t50_guess, 1.0)
        k_slow = 0.3 / max(t_span, 1.0)
        p0_all = [y[0], 0.7 * y_span, k_fast, 0.3 * y_span, k_slow]
        low_all = [-np.inf, -np.inf, 1e-7, -np.inf, 1e-8]
        up_all = [np.inf, np.inf, 100.0, np.inf, 100.0]
    else:
        raise ValueError(f"Unknown model: {model_name}")

    return p0_all, low_all, up_all


def filter_outliers_robust_mad(
    t: np.ndarray,
    y: np.ndarray,
    model_name: str = "4-Param Power-Law Logistic",
    mad_threshold: float = 3.5,
    rel_amp_floor: float = 0.03,
) -> dict:
    t = np.asarray(t, dtype=float)
    y = np.asarray(y, dtype=float)

    if len(t) < 6:
        raise ValueError("At least 6 data points are required for robust MAD outlier filtering.")

    effective_model = model_name if model_name in FIT_MODELS else "4-Param Power-Law Logistic"
    model_func = FIT_MODELS[effective_model]["func"]
    p0_all, low_all, up_all = _get_initial_guesses_and_bounds(effective_model, t, y)

    p0_clipped = [
        float(np.clip(p, lo + 1e-9 if np.isfinite(lo) else -1e12, hi - 1e-9 if np.isfinite(hi) else 1e12))
        for p, lo, hi in zip(p0_all, low_all, up_all)
    ]

    def residuals(params):
        return model_func(t, *params) - y

    amp_est = float(np.ptp(y)) if np.ptp(y) > 0 else 1.0
    res_robust = least_squares(
        residuals,
        x0=p0_clipped,
        bounds=(low_all, up_all),
        loss="soft_l1",
        f_scale=0.05 * amp_est,
        max_nfev=15000,
    )

    r = y - model_func(t, *res_robust.x)
    med_r = float(np.median(r))
    mad = float(np.median(np.abs(r - med_r)))
    sigma_mad = 1.4826 * mad

    cutoff = max(float(mad_threshold) * sigma_mad, float(rel_amp_floor) * amp_est)
    inlier_mask = np.abs(r - med_r) <= cutoff

    if np.sum(inlier_mask) < 4:
        keep_top4 = np.argsort(np.abs(r - med_r))[:4]
        inlier_mask = np.zeros(len(y), dtype=bool)
        inlier_mask[keep_top4] = True

    outlier_indices = np.where(~inlier_mask)[0]
    n_removed = int(len(outlier_indices))

    return {
        "model_used": effective_model,
        "inlier_mask": inlier_mask,
        "outlier_indices": outlier_indices,
        "n_removed": n_removed,
        "pct_removed": (n_removed / len(y)) * 100.0 if len(y) > 0 else 0.0,
        "sigma_mad": sigma_mad,
        "cutoff": cutoff,
    }


def fit_curve_data(
    model_name, t_arr, y_arr,
    t_win_min=None, t_win_max=None,
    fix_i0=None, fix_isat=None
):
    if model_name not in FIT_MODELS or model_name == "None":
        return None

    spec = FIT_MODELS[model_name]
    base_func = spec["func"]
    p_names = spec["param_names"]
    fixable_map = spec.get("fixable_indices", {})

    t_full = np.asarray(t_arr, dtype=float)
    y_full = np.asarray(y_arr, dtype=float)

    w_mask = np.ones(len(t_full), dtype=bool)
    if t_win_min is not None:
        w_mask &= (t_full >= float(t_win_min))
    if t_win_max is not None:
        w_mask &= (t_full <= float(t_win_max))

    t = t_full[w_mask]
    y = y_full[w_mask]

    if len(t) < 4:
        raise ValueError(f"Too few points ({len(t)}) inside the selected fitting time window.")

    p0_all, low_all, up_all = _get_initial_guesses_and_bounds(model_name, t, y)

    fixed_dict = {}
    if fix_i0 is not None and "I0" in fixable_map:
        fixed_dict[fixable_map["I0"]] = float(fix_i0)
    if fix_isat is not None and "Isat" in fixable_map:
        fixed_dict[fixable_map["Isat"]] = float(fix_isat)

    free_indices = [i for i in range(len(p_names)) if i not in fixed_dict]
    if len(t) < len(free_indices) + 1:
        raise ValueError(f"Not enough points ({len(t)}) for {len(free_indices)} free parameter(s).")

    if fixed_dict:
        def wrapped_func(t_in, *free_params):
            full_p = []
            f_ptr = 0
            for idx in range(len(p_names)):
                if idx in fixed_dict:
                    full_p.append(fixed_dict[idx])
                else:
                    full_p.append(free_params[f_ptr])
                    f_ptr += 1
            return base_func(t_in, *full_p)

        p0_free = [p0_all[i] for i in free_indices]
        low_free = [low_all[i] for i in free_indices]
        up_free = [up_all[i] for i in free_indices]

        popt_free, pcov_free = curve_fit(
            wrapped_func, t, y, p0=p0_free, bounds=(low_free, up_free), maxfev=15000
        )
        perr_free = (
            np.sqrt(np.maximum(np.diag(pcov_free), 0.0))
            if pcov_free is not None else np.zeros_like(popt_free)
        )

        popt = []
        perr = []
        f_ptr = 0
        for idx in range(len(p_names)):
            if idx in fixed_dict:
                popt.append(fixed_dict[idx])
                perr.append(0.0)
            else:
                popt.append(float(popt_free[f_ptr]))
                perr.append(float(perr_free[f_ptr]))
                f_ptr += 1
    else:
        popt_arr, pcov = curve_fit(
            base_func, t, y, p0=p0_all, bounds=(low_all, up_all), maxfev=15000
        )
        perr_arr = (
            np.sqrt(np.maximum(np.diag(pcov), 0.0))
            if pcov is not None else np.zeros_like(popt_arr)
        )
        popt = [float(v) for v in popt_arr]
        perr = [float(v) for v in perr_arr]

    y_pred_win = base_func(t, *popt)
    residuals_win = y - y_pred_win
    ss_res = float(np.sum(residuals_win ** 2))
    ss_tot = float(np.sum((y - np.mean(y)) ** 2))
    r2 = 1.0 - (ss_res / ss_tot) if ss_tot > 0 else 0.0

    y_pred_all_kept = base_func(t_full, *popt)

    derived_t50 = np.nan
    derived_tlag = np.nan
    if model_name == "Boltzmann Sigmoid (Origin)":
        derived_t50 = float(popt[2])
        derived_tlag = float(popt[2] - 2.0 * popt[3])
    elif model_name == "4-Param Power-Law Logistic":
        derived_t50 = float(popt[2])
        p_exp = float(popt[3])
        if p_exp > 1.0:
            t_inf = derived_t50 * ((p_exp - 1.0) / (p_exp + 1.0)) ** (1.0 / p_exp)
            slope_inf = ((popt[1] - popt[0]) * ((p_exp ** 2 - 1.0) / (4.0 * p_exp))) / max(t_inf, 1e-6)
            y_inf = base_func(t_inf, *popt)
            if slope_inf > 0:
                derived_tlag = float(t_inf - (y_inf - popt[0]) / slope_inf)
    elif model_name == "Boltzmann + Linear Drift":
        derived_t50 = float(popt[4])
        derived_tlag = float(popt[4] - 2.0 * popt[5])
    elif model_name == "Single Exponential (No Lag)":
        if popt[2] > 0:
            derived_t50 = float(np.log(2.0) / popt[2])
            derived_tlag = 0.0

    return {
        "model_name": model_name,
        "param_names": p_names,
        "popt": popt,
        "perr": perr,
        "fixed_indices": fixed_dict,
        "r2": float(r2),
        "derived_t50": derived_t50,
        "derived_tlag": derived_tlag,
        "t_win": t,
        "y_win": y,
        "y_pred_win": y_pred_win,
        "residuals_win": residuals_win,
        "y_pred": y_pred_all_kept,
        "t_win_min": t_win_min,
        "t_win_max": t_win_max,
    }


# =============================================================================
# SERIES COMPUTATION & FLEXIBLE FILE PARSING / MULTI-TOKEN NATURAL SORTING
# =============================================================================

SERIES_OPTIONS = [
    "Normalised (0-1)",
    "Raw Mean (counts)",
    "Raw - I0 (counts)",
]

FILTER_MODE_OPTIONS = [
    "Starts with prefix",
    "Contains text",
    "Numeric / Numbered only",
    "All numeric columns",
]

SEPARATOR_PRESETS = {
    "Comma (,)": ",",
    "Semicolon (;)": ";",
    "Tab (\\t)": "\t",
    "Space ( )": " ",
}


def compute_series_values(raw_mean, series_type):
    if series_type == "Raw Mean (counts)":
        return raw_mean.copy(), "Raw Mean Intensity (counts)", "0.0"
    elif series_type == "Raw - I0 (counts)":
        if len(raw_mean) == 0:
            return raw_mean.copy(), "Delta Intensity I - I0 (counts)", "0.0"
        return raw_mean - raw_mean[0], "Delta Intensity I - I0 (counts)", "0.0"
    else:
        if len(raw_mean) == 0:
            return raw_mean.copy(), "Normalised Fluorescence (a.u.)", "0.0000"
        diff = raw_mean - raw_mean[0]
        max_d = float(np.max(diff))
        norm = diff / max_d if max_d != 0 else np.zeros_like(diff)
        return norm, "Normalised Fluorescence (a.u.)", "0.0000"


def get_unique_output_dir(base_parent_dir, folder_name="Evaluated_Excel"):
    clean_name = folder_name.strip() or "Evaluated_Excel"
    candidate = os.path.join(base_parent_dir, clean_name)
    if not os.path.exists(candidate):
        return candidate
    counter = 2
    while True:
        candidate = os.path.join(base_parent_dir, f"{clean_name}_{counter}")
        if not os.path.exists(candidate):
            return candidate
        counter += 1


def _split_line(line, sep):
    if sep == " ":
        return [p.strip() for p in re.split(r"\s+", line.strip()) if p.strip() != ""]
    return [p.strip() for p in line.split(sep)]


def _parse_float_token(token, decimal_comma=False):
    t = token.strip()
    if decimal_comma:
        t = t.replace(",", ".")
    return float(t)


def _extract_sort_key(label_str, orig_index):
    s = label_str.strip()
    parts = re.split(r"(\d+(?:[.,]\d+)?)", s)
    tokens = []
    for p in parts:
        if p == "":
            continue
        if re.fullmatch(r"\d+(?:[.,]\d+)?", p):
            tokens.append((0, float(p.replace(",", "."))))
        else:
            tokens.append((1, p.lower()))
    return (tuple(tokens), orig_index)


def _format_numeric_summary(label_str):
    nums = re.findall(r"\d+(?:[.,]\d+)?", label_str.strip())
    if not nums:
        return "(text)"
    cleaned = [f"{float(n.replace(',', '.')):g}" for n in nums]
    return " -> ".join(cleaned)


def filter_and_sort_columns(raw_labels, filter_mode="Starts with prefix", filter_text="Em", sort_columns=True):
    ft = (filter_text or "").strip()
    matched_indices = []

    for i, lbl in enumerate(raw_labels):
        s = lbl.strip()
        if filter_mode == "All numeric columns":
            matched_indices.append(i)
        elif filter_mode == "Contains text":
            if not ft or (ft in s):
                matched_indices.append(i)
        elif filter_mode == "Numeric / Numbered only":
            if re.fullmatch(r"#?\s*[-+]?\d+(?:[.,]\d+)?(?:\s*(?:min|s|sec|h|hr))?", s, flags=re.IGNORECASE):
                matched_indices.append(i)
        else:
            if not ft or s.startswith(ft):
                matched_indices.append(i)

    if sort_columns and matched_indices:
        matched_indices.sort(key=lambda idx: _extract_sort_key(raw_labels[idx], idx))

    return matched_indices


def inspect_raw_file_preview(filepath, sep=",", decimal_comma=False, max_rows=35):
    with open(filepath, "r", encoding="utf-8", errors="replace") as f:
        raw_lines = [line.rstrip("\r\n") for line in f.readlines()]

    non_empty_lines = [ln for ln in raw_lines if ln.strip() != ""]
    if not non_empty_lines:
        raise ValueError("The selected file is empty.")

    data_start_idx = None
    for idx, line in enumerate(non_empty_lines):
        parts = _split_line(line, sep)
        if len(parts) > 1:
            try:
                _parse_float_token(parts[0], decimal_comma=decimal_comma)
                _parse_float_token(parts[1], decimal_comma=decimal_comma)
                data_start_idx = idx
                break
            except ValueError:
                continue

    meta = {}
    header_rows_preview = []
    if data_start_idx is not None:
        for idx in range(data_start_idx):
            parts = _split_line(non_empty_lines[idx], sep)
            header_rows_preview.append(parts)
            if len(parts) > 1 and parts[0].strip():
                meta[parts[0].strip()] = [p.strip() for p in parts[1:]]

    numeric_preview_rows = []
    total_cols = 0
    if data_start_idx is not None:
        for idx in range(data_start_idx, len(non_empty_lines)):
            parts = _split_line(non_empty_lines[idx], sep)
            while parts and parts[-1].strip() == "":
                parts.pop()
            if len(parts) > 1:
                try:
                    vals = [_parse_float_token(x, decimal_comma=decimal_comma) for x in parts]
                    total_cols = max(total_cols, len(vals) - 1)
                    if len(numeric_preview_rows) < max_rows:
                        numeric_preview_rows.append(parts)
                except ValueError:
                    continue
    else:
        for line in non_empty_lines[:max_rows]:
            parts = _split_line(line, sep)
            total_cols = max(total_cols, max(len(parts) - 1, 0))
            header_rows_preview.append(parts)

    raw_labels = meta.get("Labels", [])
    if not raw_labels and header_rows_preview:
        last_hdr = header_rows_preview[-1]
        if len(last_hdr) > 1:
            raw_labels = last_hdr[1:]

    if len(raw_labels) < total_cols:
        raw_labels = list(raw_labels) + [f"Col_{i+1}" for i in range(len(raw_labels), total_cols)]
    else:
        raw_labels = list(raw_labels[:total_cols])

    return {
        "filepath": os.path.normpath(filepath),
        "filename": os.path.basename(filepath),
        "data_found": (data_start_idx is not None and total_cols > 0 and len(numeric_preview_rows) > 0),
        "data_start_line": (data_start_idx + 1) if data_start_idx is not None else None,
        "total_data_cols": total_cols,
        "raw_labels": raw_labels,
        "header_rows": header_rows_preview[:12],
        "numeric_rows": numeric_preview_rows,
        "meta_keys": list(meta.keys()),
    }


def parse_fluorimeter_txt(
    filepath,
    required_prefix="Em",
    filter_mode="Starts with prefix",
    sep=",",
    decimal_comma=False,
    sort_columns=True,
):
    with open(filepath, "r", encoding="utf-8", errors="replace") as f:
        lines = [line.rstrip("\r\n") for line in f.readlines()]

    non_empty = [ln for ln in lines if ln.strip() != ""]
    title = _split_line(non_empty[0], sep)[0].strip() if non_empty else os.path.basename(filepath)

    data_start_idx = None
    for idx, line in enumerate(non_empty):
        parts = _split_line(line, sep)
        if len(parts) > 1:
            try:
                _parse_float_token(parts[0], decimal_comma=decimal_comma)
                _parse_float_token(parts[1], decimal_comma=decimal_comma)
                data_start_idx = idx
                break
            except ValueError:
                continue

    if data_start_idx is None:
        raise ValueError(
            f"No numeric spectrum data found in '{os.path.basename(filepath)}' using separator {repr(sep)}."
        )

    meta = {}
    header_candidates = []
    for idx in range(data_start_idx):
        parts = _split_line(non_empty[idx], sep)
        header_candidates.append(parts)
        if len(parts) > 1 and parts[0].strip():
            key = parts[0].strip()
            vals = [p.strip() for p in parts[1:]]
            meta[key] = vals

    data_rows = []
    for idx in range(data_start_idx, len(non_empty)):
        parts = _split_line(non_empty[idx], sep)
        while parts and parts[-1].strip() == "":
            parts.pop()
        if len(parts) > 1:
            vals = [_parse_float_token(x, decimal_comma=decimal_comma) for x in parts]
            data_rows.append(vals)

    if not data_rows:
        raise ValueError(f"Numeric data block is empty in '{os.path.basename(filepath)}'.")

    min_len = min(len(r) for r in data_rows)
    arr = np.array([r[:min_len] for r in data_rows], dtype=float)
    wavelengths = arr[:, 0]
    all_intensities = arr[:, 1:]
    total_cols = all_intensities.shape[1]

    raw_labels = meta.get("Labels", [])
    if not raw_labels and header_candidates:
        last_hdr = header_candidates[-1]
        if len(last_hdr) > 1:
            raw_labels = last_hdr[1:]

    if len(raw_labels) < total_cols:
        raw_labels = list(raw_labels) + [f"Col_{i+1}" for i in range(len(raw_labels), total_cols)]
    else:
        raw_labels = list(raw_labels[:total_cols])

    valid_indices = filter_and_sort_columns(
        raw_labels,
        filter_mode=filter_mode,
        filter_text=required_prefix,
        sort_columns=sort_columns,
    )

    valid_set = set(valid_indices)
    skipped_labels = [
        raw_labels[i] for i in range(total_cols)
        if i not in valid_set
    ]

    if not valid_indices:
        raise ValueError(
            f"No columns matched mode '{filter_mode}' (filter='{required_prefix}') in {os.path.basename(filepath)}. "
            f"Detected headers: {', '.join(raw_labels[:10])}"
        )

    intensities = all_intensities[:, valid_indices]
    labels = [raw_labels[i] for i in valid_indices]
    n_cycles = intensities.shape[1]

    filtered_meta = {}
    for k, v_list in meta.items():
        if len(v_list) >= total_cols:
            filtered_meta[k] = [v_list[i] for i in valid_indices]
        else:
            non_empty_v = [x for x in v_list if x != ""]
            filtered_meta[k] = non_empty_v

    max_idx = np.argmax(intensities, axis=0)
    lmax_arr = wavelengths[max_idx]

    return {
        "filepath": os.path.normpath(filepath),
        "folder_name": os.path.basename(os.path.dirname(filepath)),
        "filename": os.path.splitext(os.path.basename(filepath))[0],
        "title": title,
        "meta": filtered_meta,
        "labels": labels,
        "skipped_labels": skipped_labels,
        "wavelengths": wavelengths,
        "intensities": intensities,
        "lmax_all": lmax_arr,
        "n_cycles": n_cycles,
        "total_raw_cols": total_cols,
        "parse_opts": {
            "sep": sep,
            "decimal_comma": decimal_comma,
            "filter_mode": filter_mode,
            "filter_text": required_prefix,
            "sort_columns": sort_columns,
        },
        "dropped_set": set(),
        "fit_result": None,
        "fit_error": None,
    }


# =============================================================================
# FILE IMPORT & COLUMN PREVIEW DIALOG (STEP 1 CHECKER)
# =============================================================================

class FileImportPreviewDialog(tk.Toplevel):
    def __init__(
        self,
        parent,
        filepaths,
        init_sep=",",
        init_decimal_comma=False,
        init_filter_mode="Starts with prefix",
        init_filter_text="Em",
        init_sort_columns=True,
    ):
        super().__init__(parent)
        self.title(f"{APP_TITLE} — Step 1: File Import Settings & Column Preview")
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w = min(1120, int(sw * 0.90))
        h = min(700, int(sh * 0.85))
        self.geometry(f"{w}x{h}")
        self.minsize(820, 480)
        self.transient(parent)
        self.grab_set()

        self.filepaths = [os.path.normpath(p) for p in filepaths]
        self.result = None

        preset_match = None
        for label_k, val_sep in SEPARATOR_PRESETS.items():
            if val_sep == init_sep:
                preset_match = label_k
                break

        self.var_sep_choice = tk.StringVar(value=preset_match if preset_match else "Custom")
        self.var_custom_sep = tk.StringVar(value="" if preset_match else init_sep)
        self.var_decimal_comma = tk.BooleanVar(value=init_decimal_comma)
        self.var_filter_mode = tk.StringVar(value=init_filter_mode)
        self.var_filter_text = tk.StringVar(value=init_filter_text)
        self.var_sort_cols = tk.BooleanVar(value=init_sort_columns)
        self.var_preview_status = tk.StringVar(value="")

        self._build_ui()
        if self.filepaths:
            self.cb_files.current(0)
        self._on_filter_mode_changed()
        self.refresh_preview()

    def _get_effective_separator(self):
        choice = self.var_sep_choice.get()
        if choice in SEPARATOR_PRESETS:
            return SEPARATOR_PRESETS[choice]
        custom = self.var_custom_sep.get()
        if custom == "\\t":
            return "\t"
        return custom if custom else ","

    def _build_ui(self):
        main_f = ttk.Frame(self, padding=10)
        main_f.pack(fill=tk.BOTH, expand=True)

        btn_row = ttk.Frame(main_f)
        btn_row.pack(fill=tk.X, side=tk.BOTTOM)

        ttk.Button(btn_row, text="Cancel", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))

        self.btn_confirm = ttk.Button(btn_row, text="✔ Confirm & Import File(s)", command=self._on_confirm, cursor="hand2", style="Success.TButton")
        self.btn_confirm.pack(side=tk.RIGHT)

        ttk.Label(
            main_f,
            textvariable=self.var_preview_status,
            font=("Segoe UI", 9, "bold"),
            foreground="#1F4E78",
        ).pack(anchor="w", side=tk.BOTTOM, pady=(0, 6))

        file_bar = create_info_labelframe(main_f, "File to Inspect", "import_preview", padding=8)
        file_bar.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(file_bar, text="Preview File:").pack(side=tk.LEFT, padx=(0, 6))
        display_names = [f"{i+1}. {os.path.basename(p)}" for i, p in enumerate(self.filepaths)]
        self.cb_files = ttk.Combobox(file_bar, values=display_names, state="readonly", width=55)
        self.cb_files.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        self.cb_files.bind("<<ComboboxSelected>>", lambda _e: self.refresh_preview())

        ttk.Label(
            file_bar,
            text=f"Total queued: {len(self.filepaths)} file(s)",
            font=("Segoe UI", 9, "bold"),
            foreground="#1F4E78",
        ).pack(side=tk.RIGHT)

        ctrl_grid = ttk.Frame(main_f)
        ctrl_grid.pack(fill=tk.X, pady=(0, 8))

        lf_sep = create_info_labelframe(ctrl_grid, "1. Delimiter & Decimal Format", "import_preview", padding=8)
        lf_sep.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))

        row_s1 = ttk.Frame(lf_sep)
        row_s1.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(row_s1, text="Column Separator:").pack(side=tk.LEFT, padx=(0, 6))
        sep_values = list(SEPARATOR_PRESETS.keys()) + ["Custom"]
        cb_sep = ttk.Combobox(row_s1, textvariable=self.var_sep_choice, values=sep_values, state="readonly", width=16)
        cb_sep.pack(side=tk.LEFT, padx=(0, 6))
        cb_sep.bind("<<ComboboxSelected>>", lambda _e: self._on_sep_choice_changed())

        self.ent_custom_sep = ttk.Entry(row_s1, textvariable=self.var_custom_sep, width=6, state=tk.DISABLED)
        self.ent_custom_sep.pack(side=tk.LEFT, padx=(0, 8))
        self.ent_custom_sep.bind("<Return>", lambda _e: self.refresh_preview())
        self.ent_custom_sep.bind("<FocusOut>", lambda _e: self.refresh_preview())

        row_s2 = ttk.Frame(lf_sep)
        row_s2.pack(fill=tk.X)
        chk_dec = ttk.Checkbutton(
            row_s2,
            text="Decimal comma in numbers (e.g. 485,5 -> 485.5)",
            variable=self.var_decimal_comma,
            command=self.refresh_preview,
        )
        chk_dec.pack(side=tk.LEFT)

        lf_flt = create_info_labelframe(ctrl_grid, "2. Column Filter & Natural Sorting", "import_preview", padding=8)
        lf_flt.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(6, 0))

        row_f1 = ttk.Frame(lf_flt)
        row_f1.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(row_f1, text="Filter Mode:").pack(side=tk.LEFT, padx=(0, 6))
        cb_mode = ttk.Combobox(
            row_f1, textvariable=self.var_filter_mode, values=FILTER_MODE_OPTIONS, state="readonly", width=23
        )
        cb_mode.pack(side=tk.LEFT, padx=(0, 10))
        cb_mode.bind("<<ComboboxSelected>>", lambda _e: self._on_filter_mode_changed())

        ttk.Label(row_f1, text="Prefix / Text:").pack(side=tk.LEFT, padx=(0, 4))
        self.ent_filter_txt = ttk.Entry(row_f1, textvariable=self.var_filter_text, width=12)
        self.ent_filter_txt.pack(side=tk.LEFT, padx=(0, 6))
        self.ent_filter_txt.bind("<Return>", lambda _e: self.refresh_preview())
        self.ent_filter_txt.bind("<FocusOut>", lambda _e: self.refresh_preview())

        ttk.Button(row_f1, text="Update Preview", command=self.refresh_preview).pack(side=tk.RIGHT)

        row_f2 = ttk.Frame(lf_flt)
        row_f2.pack(fill=tk.X)
        chk_sort = ttk.Checkbutton(
            row_f2,
            text="Multi-number natural sort (Em1 1, Em1 2, ..., Em1 10 / mérés1, mérés1.5, mérés2)",
            variable=self.var_sort_cols,
            command=self.refresh_preview,
        )
        chk_sort.pack(side=tk.LEFT)

        nb = ttk.Notebook(main_f)
        nb.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        tab_table = ttk.Frame(nb, padding=4)
        tab_cols = ttk.Frame(nb, padding=4)
        nb.add(tab_table, text=" 📊 Data Table Preview (Filtered & Sorted Columns) ")
        nb.add(tab_cols, text=" 🔍 Column Header Mapping (Matched vs. Excluded) ")

        t1_wrap = ttk.Frame(tab_table)
        t1_wrap.pack(fill=tk.BOTH, expand=True)

        self.tree_data_prev = ttk.Treeview(t1_wrap, show="headings")
        vsb1 = ttk.Scrollbar(t1_wrap, orient=tk.VERTICAL, command=self.tree_data_prev.yview)
        hsb1 = ttk.Scrollbar(t1_wrap, orient=tk.HORIZONTAL, command=self.tree_data_prev.xview)
        self.tree_data_prev.configure(yscrollcommand=vsb1.set, xscrollcommand=hsb1.set)

        self.tree_data_prev.grid(row=0, column=0, sticky="nsew")
        vsb1.grid(row=0, column=1, sticky="ns")
        hsb1.grid(row=1, column=0, sticky="ew")
        t1_wrap.rowconfigure(0, weight=1)
        t1_wrap.columnconfigure(0, weight=1)

        self.tree_data_prev.tag_configure("meta_row", background="#F2F4F8", foreground="#333F4F")
        self.tree_data_prev.tag_configure("num_row", background="#FFFFFF", foreground="#000000")

        t2_wrap = ttk.Frame(tab_cols)
        t2_wrap.pack(fill=tk.BOTH, expand=True)

        self.tree_col_map = ttk.Treeview(
            t2_wrap,
            columns=("orig_pos", "header", "sort_key", "status"),
            show="headings",
        )
        self.tree_col_map.heading("orig_pos", text="Original Col #")
        self.tree_col_map.heading("header", text="Detected Column Header")
        self.tree_col_map.heading("sort_key", text="Extracted Numeric Sequence")
        self.tree_col_map.heading("status", text="Import Action")

        self.tree_col_map.column("orig_pos", width=110, anchor="center")
        self.tree_col_map.column("header", width=260, anchor="w")
        self.tree_col_map.column("sort_key", width=200, anchor="center")
        self.tree_col_map.column("status", width=220, anchor="center")

        vsb2 = ttk.Scrollbar(t2_wrap, orient=tk.VERTICAL, command=self.tree_col_map.yview)
        self.tree_col_map.configure(yscrollcommand=vsb2.set)
        self.tree_col_map.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb2.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree_col_map.tag_configure("kept", background="#E2EFDA", foreground="#274E13")
        self.tree_col_map.tag_configure("excluded", background="#FCE4D6", foreground="#833C0C")

    def _on_sep_choice_changed(self):
        is_custom = self.var_sep_choice.get() == "Custom"
        self.ent_custom_sep.configure(state=tk.NORMAL if is_custom else tk.DISABLED)
        self.refresh_preview()

    def _on_filter_mode_changed(self):
        mode = self.var_filter_mode.get()
        needs_text = mode in ("Starts with prefix", "Contains text")
        self.ent_filter_txt.configure(state=tk.NORMAL if needs_text else tk.DISABLED)
        self.refresh_preview()

    def refresh_preview(self):
        for r in self.tree_data_prev.get_children():
            self.tree_data_prev.delete(r)
        for r in self.tree_col_map.get_children():
            self.tree_col_map.delete(r)

        idx = self.cb_files.current()
        if not (0 <= idx < len(self.filepaths)):
            return

        fp = self.filepaths[idx]
        sep = self._get_effective_separator()
        dec_comma = self.var_decimal_comma.get()
        f_mode = self.var_filter_mode.get()
        f_text = self.var_filter_text.get().strip()
        do_sort = self.var_sort_cols.get()

        try:
            info = inspect_raw_file_preview(fp, sep=sep, decimal_comma=dec_comma, max_rows=35)
        except Exception as exc:
            self.var_preview_status.set(f"Preview Error: {exc}")
            return

        raw_labels = info["raw_labels"]
        matched_indices = filter_and_sort_columns(
            raw_labels, filter_mode=f_mode, filter_text=f_text, sort_columns=do_sort
        )

        order_lookup = {col_idx: rank + 1 for rank, col_idx in enumerate(matched_indices)}
        for orig_i, lbl in enumerate(raw_labels):
            key_disp = _format_numeric_summary(lbl)
            if orig_i in order_lookup:
                st_txt = f"INCLUDED (Order #{order_lookup[orig_i]})"
                tag = "kept"
            else:
                st_txt = "Excluded by filter"
                tag = "excluded"
            self.tree_col_map.insert(
                "", tk.END, values=(orig_i + 1, lbl, key_disp, st_txt), tags=(tag,)
            )

        if not info["data_found"]:
            max_c = max((len(r) for r in info["header_rows"]), default=1)
            cols = [f"c{i}" for i in range(max_c)]
            self.tree_data_prev["columns"] = cols
            for i, c in enumerate(cols):
                self.tree_data_prev.heading(c, text=f"Raw Col {i+1}")
                self.tree_data_prev.column(c, width=120, anchor="w")
            for r in info["header_rows"]:
                padded = r + [""] * (max_c - len(r))
                self.tree_data_prev.insert("", tk.END, values=padded, tags=("meta_row",))
            self.var_preview_status.set(
                "Warning: Could not detect numeric rows with this separator. Adjust 'Column Separator' above."
            )
            return

        display_indices = matched_indices if matched_indices else list(range(len(raw_labels)))
        max_preview_cols = min(len(display_indices), 40)
        shown_indices = display_indices[:max_preview_cols]

        col_ids = ["wl"] + [f"d_{k}" for k in range(len(shown_indices))]
        self.tree_data_prev["columns"] = col_ids

        self.tree_data_prev.heading("wl", text="Wavelength (X)")
        self.tree_data_prev.column("wl", width=115, anchor="e")

        for k, orig_i in enumerate(shown_indices):
            cid = f"d_{k}"
            hdr_lbl = raw_labels[orig_i]
            if not matched_indices:
                hdr_lbl = f"[UNMATCHED] {hdr_lbl}"
            self.tree_data_prev.heading(cid, text=hdr_lbl)
            self.tree_data_prev.column(cid, width=95, anchor="e")

        for h_row in info["header_rows"]:
            row_vals = [h_row[0] if len(h_row) > 0 else ""]
            for orig_i in shown_indices:
                val = h_row[orig_i + 1] if (orig_i + 1) < len(h_row) else ""
                row_vals.append(val)
            self.tree_data_prev.insert("", tk.END, values=row_vals, tags=("meta_row",))

        for n_row in info["numeric_rows"]:
            row_vals = [n_row[0] if len(n_row) > 0 else ""]
            for orig_i in shown_indices:
                val = n_row[orig_i + 1] if (orig_i + 1) < len(n_row) else ""
                row_vals.append(val)
            self.tree_data_prev.insert("", tk.END, values=row_vals, tags=("num_row",))

        trunc_note = f" (showing first {max_preview_cols})" if len(display_indices) > max_preview_cols else ""
        self.var_preview_status.set(
            f"Detected {info['total_data_cols']} data column(s) starting at line {info['data_start_line']} | "
            f"Matched: {len(matched_indices)} column(s){trunc_note} | "
            f"Order: {', '.join(raw_labels[i] for i in matched_indices[:6])}{'...' if len(matched_indices) > 6 else ''}"
        )

    def _on_confirm(self):
        self.result = {
            "sep": self._get_effective_separator(),
            "decimal_comma": self.var_decimal_comma.get(),
            "filter_mode": self.var_filter_mode.get(),
            "filter_text": self.var_filter_text.get().strip(),
            "sort_columns": self.var_sort_cols.get(),
        }
        self.destroy()


# =============================================================================
# EDITABLE PYTHON & LATEX (PGFPLOTS) FIGURE EXPORTERS
# =============================================================================

def _latex_escape(text):
    repl = {
        "\\": r"\textbackslash{}",
        "_": r"\_",
        "%": r"\%",
        "&": r"\&",
        "#": r"\#",
        "$": r"\$",
        "{": r"\{",
        "}": r"\}",
        "~": r"\textasciitilde{}",
        "^": r"\textasciicircum{}",
    }
    out = str(text)
    for k, v in repl.items():
        out = out.replace(k, v)
    return out


def collect_plot_export_bundle(
    items, selected_indices, dt_min, center_wl, half_width,
    series_type, show_fits, show_numbers
):
    wl_min = center_wl - half_width
    wl_max = center_wl + half_width
    _, y_label, _ = compute_series_values(np.array([0.0, 1.0]), series_type)

    curves = []
    for c_i, item_idx in enumerate(selected_indices):
        it = items[item_idx]
        wl = it['wavelengths']
        intens = it['intensities']
        n_cyc = it['n_cycles']
        dropped = it['dropped_set']
        keep_idx = [k for k in range(n_cyc) if k not in dropped]
        drop_idx = sorted(dropped)

        mask = (wl >= wl_min) & (wl <= wl_max)
        if not np.any(mask) or not keep_idx:
            continue

        raw_mean = np.mean(intens[mask, :], axis=0)
        times_all = np.arange(n_cyc, dtype=float) * dt_min

        if series_type == "Raw Mean (counts)":
            y_all = raw_mean.copy()
        elif series_type == "Raw - I0 (counts)":
            ref_i0 = raw_mean[keep_idx[0]]
            y_all = raw_mean - ref_i0
        else:
            ref_i0 = raw_mean[keep_idx[0]]
            diff_all = raw_mean - ref_i0
            max_kept = float(np.max(diff_all[keep_idx]))
            y_all = diff_all / max_kept if max_kept != 0 else np.zeros_like(diff_all)

        t_kept = times_all[keep_idx]
        y_kept = y_all[keep_idx]
        t_drop = times_all[drop_idx] if drop_idx else np.array([], dtype=float)
        y_drop = y_all[drop_idx] if drop_idx else np.array([], dtype=float)

        fr = it.get('fit_result')
        fit_dict = None
        if (
            show_fits
            and fr is not None
            and fr.get('series_type') == series_type
            and len(keep_idx) > 1
        ):
            spec = FIT_MODELS[fr['model_name']]
            t_win = fr['t_win']
            t_dense = np.linspace(float(np.min(t_win)), float(np.max(t_win)), 250)
            y_dense = spec["func"](t_dense, *fr['popt'])
            fit_dict = {
                "model_name": fr['model_name'],
                "short_model": fr['model_name'].split()[0],
                "r2": float(fr['r2']),
                "param_names": list(fr['param_names']),
                "popt": [float(v) for v in fr['popt']],
                "perr": [float(v) for v in fr['perr']],
                "t_fit": t_dense,
                "y_fit": y_dense,
            }

        curves.append({
            "name": it['filename'],
            "color": MULTI_CURVE_COLORS[c_i % len(MULTI_CURVE_COLORS)],
            "pgf_marker": PGF_MARKERS[c_i % len(PGF_MARKERS)],
            "t_kept": t_kept,
            "y_kept": y_kept,
            "kept_cycle_nums": [k + 1 for k in keep_idx],
            "t_drop": t_drop,
            "y_drop": y_drop,
            "fit": fit_dict,
        })

    return {
        "series_type": series_type,
        "y_label": y_label,
        "x_label": "Time (min)",
        "wl_min": wl_min,
        "wl_max": wl_max,
        "show_numbers": show_numbers,
        "curves": curves,
    }


def generate_editable_python_script(bundle, out_py_path):
    def fmt_arr(arr):
        return "[" + ", ".join(f"{float(v):.6g}" for v in arr) + "]"

    lines = [
        '"""',
        f'Standalone Editable Publication Figure Script (Generated by {APP_TITLE})',
        f'Series: {bundle["series_type"]} | Wavelength window: {bundle["wl_min"]:.1f}-{bundle["wl_max"]:.1f} nm',
        '"""',
        'import numpy as np',
        'import matplotlib.pyplot as plt',
        '',
        'FIG_WIDTH_IN = 6.8',
        'FIG_HEIGHT_IN = 4.6',
        'FONT_FAMILY = "DejaVu Sans"',
        'FONT_SIZE = 10',
        f'X_LABEL = "{bundle["x_label"]}"',
        f'Y_LABEL = "{bundle["y_label"]}"',
        'PLOT_TITLE = ""',
        'LEGEND_LOC = "best"',
        f'SHOW_POINT_NUMBERS = {str(bundle["show_numbers"])}',
        'SHOW_DROPPED_OUTLIERS = False',
        'SAVE_PDF = True',
        'SAVE_PNG = True',
        'PNG_DPI = 300',
        '',
        'plt.rcParams.update({',
        '    "font.family": FONT_FAMILY,',
        '    "font.size": FONT_SIZE,',
        '    "axes.linewidth": 1.1,',
        '    "xtick.direction": "in",',
        '    "ytick.direction": "in",',
        '    "xtick.top": True,',
        '    "ytick.right": True,',
        '})',
        '',
        'DATASETS = [',
    ]

    markers_py = ["o", "s", "^", "D", "v", "p", "h", "<", ">", "*"]
    for idx, c in enumerate(bundle["curves"]):
        mk = markers_py[idx % len(markers_py)]
        lines.append("    {")
        lines.append(f'        "label": "{c["name"]}",')
        lines.append(f'        "color": "{c["color"]}",')
        lines.append(f'        "marker": "{mk}",')
        lines.append(f'        "t": np.array({fmt_arr(c["t_kept"])}),')
        lines.append(f'        "y": np.array({fmt_arr(c["y_kept"])}),')
        lines.append(f'        "cycle_nums": {c["kept_cycle_nums"]},')
        lines.append(f'        "t_drop": np.array({fmt_arr(c["t_drop"])}),')
        lines.append(f'        "y_drop": np.array({fmt_arr(c["y_drop"])}),')
        if c["fit"] is not None:
            f = c["fit"]
            p_summary = ", ".join(f"{pn}={pv:.4g}" for pn, pv in zip(f["param_names"], f["popt"]))
            lines.append('        "fit": {')
            lines.append(f'            "model": "{f["model_name"]}",')
            lines.append(f'            "short_model": "{f["short_model"]}",')
            lines.append(f'            "r2": {f["r2"]:.5f},')
            lines.append(f'            "params_comment": "{p_summary}",')
            lines.append(f'            "t_fit": np.array({fmt_arr(f["t_fit"])}),')
            lines.append(f'            "y_fit": np.array({fmt_arr(f["y_fit"])}),')
            lines.append('        },')
        else:
            lines.append('        "fit": None,')
        lines.append("    },")

    lines.extend([
        ']',
        '',
        'fig, ax = plt.subplots(figsize=(FIG_WIDTH_IN, FIG_HEIGHT_IN))',
        '',
        'for ds in DATASETS:',
        '    if ds["fit"] is not None:',
        '        fit_lbl = f\'{ds["label"]} ({ds["fit"]["short_model"]}, $R^2$={ds["fit"]["r2"]:.3f})\'',
        '        ax.scatter(ds["t"], ds["y"], color=ds["color"], marker=ds["marker"], s=28, alpha=0.80, zorder=2)',
        '        ax.plot(ds["fit"]["t_fit"], ds["fit"]["y_fit"], color=ds["color"], linestyle="-", linewidth=2.0, zorder=3, label=fit_lbl)',
        '    else:',
        '        ax.plot(ds["t"], ds["y"], color=ds["color"], marker=ds["marker"], markersize=5.0, linestyle="-", linewidth=1.6, zorder=2, label=ds["label"])',
        '',
        '    if SHOW_DROPPED_OUTLIERS and len(ds["t_drop"]) > 0:',
        '        ax.scatter(ds["t_drop"], ds["y_drop"], color="#C00000", marker="x", s=55, linewidths=1.8, zorder=4)',
        '',
        '    if SHOW_POINT_NUMBERS:',
        '        for num, tx, ty in zip(ds["cycle_nums"], ds["t"], ds["y"]):',
        '            ax.annotate(str(num), (tx, ty), xytext=(0, 5), textcoords="offset points", ha="center", fontsize=7, color=ds["color"])',
        '',
        'ax.set_xlabel(X_LABEL, fontweight="bold")',
        'ax.set_ylabel(Y_LABEL, fontweight="bold")',
        'if PLOT_TITLE:',
        '    ax.set_title(PLOT_TITLE, fontweight="bold")',
        '',
        'ax.grid(True, linestyle="--", alpha=0.3)',
        'ax.legend(loc=LEGEND_LOC, frameon=True, fontsize=8.5)',
        'fig.tight_layout()',
        '',
        'base_name = __file__.rsplit(".", 1)[0]',
        'if SAVE_PDF:',
        '    fig.savefig(f"{base_name}.pdf", bbox_inches="tight")',
        'if SAVE_PNG:',
        '    fig.savefig(f"{base_name}.png", dpi=PNG_DPI, bbox_inches="tight")',
        '',
        'plt.show()',
    ])

    with open(out_py_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def generate_editable_latex_pgfplots(bundle, out_tex_path):
    x_lbl = _latex_escape(bundle["x_label"])
    y_lbl = _latex_escape(bundle["y_label"])

    lines = [
        rf"% Standalone Editable LaTeX / PGFPlots Figure (Generated by {APP_TITLE})",
        rf"% Series: {bundle['series_type']} | Window: {bundle['wl_min']:.1f}-{bundle['wl_max']:.1f} nm",
        r"\documentclass[border=4pt]{standalone}",
        r"\usepackage[utf8]{inputenc}",
        r"\usepackage[T1]{fontenc}",
        r"\usepackage{pgfplots}",
        r"\pgfplotsset{compat=1.18}",
        r"\usepackage{xcolor}",
        r"\usepackage[version=4]{mhchem}",
        "",
    ]

    for idx, c in enumerate(bundle["curves"]):
        hex_clean = c["color"].lstrip("#")
        lines.append(rf"\definecolor{{curveCol{idx+1}}}{{HTML}}{{{hex_clean}}}")

    lines.extend([
        "",
        r"\begin{document}",
        r"\begin{tikzpicture}",
        r"\begin{axis}[",
        r"    width=12.5cm,",
        r"    height=8.2cm,",
        rf"    xlabel={{{x_lbl}}},",
        rf"    ylabel={{{y_lbl}}},",
        r"    label style={font=\bfseries\small},",
        r"    tick label style={font=\footnotesize},",
        r"    grid=major,",
        r"    grid style={dashed, gray!30},",
        r"    legend pos=south east,",
        r"    legend cell align=left,",
        r"    legend style={font=\scriptsize, fill=white, fill opacity=0.88, draw=gray!50},",
        r"    thick,",
        r"]",
        "",
    ])

    for idx, c in enumerate(bundle["curves"]):
        col_name = f"curveCol{idx+1}"
        mk = c["pgf_marker"]
        esc_name = _latex_escape(c["name"])
        coords_meas = " ".join(f"({float(tx):.4g},{float(ty):.5g})" for tx, ty in zip(c["t_kept"], c["y_kept"]))

        if c["fit"] is not None:
            f = c["fit"]
            esc_mod = _latex_escape(f["short_model"])
            coords_fit = " ".join(f"({float(tx):.4g},{float(ty):.5g})" for tx, ty in zip(f["t_fit"], f["y_fit"]))
            lines.append(
                rf"\addplot[only marks, mark={mk}, mark size=1.8pt, color={col_name}, opacity=0.78, forget plot] "
                rf"coordinates {{{coords_meas}}};"
            )
            lines.append(
                rf"\addplot[smooth, very thick, color={col_name}] "
                rf"coordinates {{{coords_fit}}};"
            )
            lines.append(rf"\addlegendentry{{{esc_name} ({esc_mod}, $R^2={f['r2']:.3f}$)}}")
            lines.append("")
        else:
            lines.append(
                rf"\addplot[mark={mk}, mark size=1.8pt, thick, color={col_name}] "
                rf"coordinates {{{coords_meas}}};"
            )
            lines.append(rf"\addlegendentry{{{esc_name}}}")
            lines.append("")

    lines.extend([
        r"\end{axis}",
        r"\end{tikzpicture}",
        r"\end{document}",
    ])

    with open(out_tex_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


# =============================================================================
# EXCEL EXPORT FUNCTIONS
# =============================================================================

def style_header_cell(cell, fill_hex="1F4E78", font_color="FFFFFF"):
    cell.font = Font(name="Calibri", size=11, bold=True, color=font_color)
    cell.fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center")


def configure_scatter_chart(
    chart, title_str, x_title, y_title,
    x_num_fmt="0", y_num_fmt="0.0", width=18, height=11, has_legend=False
):
    chart.style = 2
    chart.width = width
    chart.height = height

    chart.title = title_str
    chart.title.overlay = False

    chart.x_axis.delete = False
    chart.x_axis.axPos = "b"
    chart.x_axis.tickLblPos = "nextTo"
    chart.x_axis.majorTickMark = "out"
    chart.x_axis.minorTickMark = "none"
    chart.x_axis.number_format = x_num_fmt
    chart.x_axis.title = x_title
    chart.x_axis.title.overlay = False

    chart.y_axis.delete = False
    chart.y_axis.axPos = "l"
    chart.y_axis.tickLblPos = "nextTo"
    chart.y_axis.majorTickMark = "out"
    chart.y_axis.minorTickMark = "none"
    chart.y_axis.number_format = y_num_fmt
    chart.y_axis.title = y_title
    chart.y_axis.title.overlay = False

    if has_legend:
        chart.legend.position = "r"
        chart.legend.overlay = False
        chart.layout = Layout(
            manualLayout=ManualLayout(xMode="edge", yMode="edge", x=0.14, y=0.14, w=0.62, h=0.68)
        )
    else:
        chart.legend = None
        chart.layout = Layout(
            manualLayout=ManualLayout(xMode="edge", yMode="edge", x=0.15, y=0.14, w=0.80, h=0.68)
        )


def build_clean_dataset(
    parsed_item, export_name, dt_min, center_wl, half_width,
    fit_series_type, fit_model_name, fit_kwargs=None
):
    total_valid = parsed_item['n_cycles']
    dropped = parsed_item['dropped_set']
    keep_indices = [i for i in range(total_valid) if i not in dropped]
    if not keep_indices:
        raise ValueError(f"All points were dropped in '{export_name}'. At least 1 point must remain.")

    removed_info = [
        f"#{i+1} ({parsed_item['labels'][i]}, t={i * dt_min:.1f} min)"
        for i in sorted(dropped)
    ]

    filtered_meta = {}
    for k, v_list in parsed_item['meta'].items():
        if len(v_list) == total_valid:
            filtered_meta[k] = [v_list[i] for i in keep_indices]
        else:
            filtered_meta[k] = v_list

    wl = parsed_item['wavelengths']
    intens = parsed_item['intensities'][:, keep_indices]
    wl_min_target = center_wl - half_width
    wl_max_target = center_wl + half_width
    mask = (wl >= wl_min_target) & (wl <= wl_max_target)
    if not np.any(mask):
        raise ValueError(f"Target wavelength window ({wl_min_target}-{wl_max_target} nm) outside measured range.")

    t_arr = np.array(keep_indices, dtype=float) * float(dt_min)
    raw_mean = np.mean(intens[mask, :], axis=0)
    diff_i0 = raw_mean - raw_mean[0]
    max_diff = float(np.max(diff_i0))
    norm = diff_i0 / max_diff if max_diff != 0 else np.zeros_like(diff_i0)

    fit_res = parsed_item.get('fit_result')
    fit_err = parsed_item.get('fit_error')
    if fit_res is None and fit_model_name and fit_model_name != "None":
        y_target, _, _ = compute_series_values(raw_mean, fit_series_type)
        kw = fit_kwargs or {}
        try:
            fit_res = fit_curve_data(fit_model_name, t_arr, y_target, **kw)
            fit_res["series_type"] = fit_series_type
            fit_err = None
        except Exception as exc:
            fit_res = None
            fit_err = str(exc)

    return {
        'filepath': parsed_item['filepath'],
        'filename': export_name,
        'title': parsed_item['title'],
        'meta': filtered_meta,
        'labels': [parsed_item['labels'][i] for i in keep_indices],
        'skipped_labels': parsed_item['skipped_labels'],
        'removed_outliers': removed_info,
        'wavelengths': wl,
        'intensities': intens,
        'n_cycles': len(keep_indices),
        'total_raw_cols': parsed_item['total_raw_cols'],
        'cycle_indices': keep_indices,
        'time': t_arr,
        'raw': raw_mean,
        'diff': diff_i0,
        'norm': norm,
        'fit_result': fit_res,
        'fit_error': fit_err,
    }


def create_individual_excel(parsed, dt_min, center_wl, half_width, filter_desc, output_dir):
    wb = openpyxl.Workbook()
    ws_spec = wb.active
    ws_spec.title = "1_Spectra_LambdaMax"
    ws_kin = wb.create_sheet(title="2_Kinetics")
    ws_meta = wb.create_sheet(title="3_Metadata")

    wl = parsed['wavelengths']
    intens = parsed['intensities']
    n_wl, n_cyc = intens.shape
    labels = parsed['labels']
    orig_indices = parsed['cycle_indices']

    wl_min_target = center_wl - half_width
    wl_max_target = center_wl + half_width

    ws_spec["A1"] = f"Measurement: {parsed['title']}"
    ws_spec["A1"].font = Font(name="Calibri", size=13, bold=True, color="1F4E78")

    ws_spec["A2"] = "Target Window (nm):"
    ws_spec["B2"] = wl_min_target
    ws_spec["C2"] = wl_max_target
    ws_spec["D2"] = "Center (nm):"
    ws_spec["E2"] = center_wl
    ws_spec["F2"] = "Half-Width (nm):"
    ws_spec["G2"] = half_width
    outlier_note = f" | Dropped outliers: {len(parsed['removed_outliers'])}" if parsed['removed_outliers'] else ""
    ws_spec["H2"] = f"Filter: {filter_desc} ({n_cyc}/{parsed['total_raw_cols']} cols kept{outlier_note})"
    ws_spec["H2"].font = Font(italic=True, color="595959")

    for c in ["B2", "C2", "E2", "G2"]:
        ws_spec[c].font = Font(bold=True, color="0000FF")
        ws_spec[c].number_format = "0.0"

    header_row = 4
    ws_spec.cell(row=header_row, column=1, value="Wavelength (nm)")
    style_header_cell(ws_spec.cell(row=header_row, column=1))

    for j in range(n_cyc):
        cell = ws_spec.cell(row=header_row, column=j + 2, value=labels[j])
        style_header_cell(cell)

    data_start_row = 5
    data_end_row = data_start_row + n_wl - 1

    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    for i in range(n_wl):
        r = data_start_row + i
        c_wl = ws_spec.cell(row=r, column=1, value=float(wl[i]))
        c_wl.number_format = "0.00"
        c_wl.font = Font(bold=True)
        c_wl.alignment = Alignment(horizontal="right")
        if wl_min_target <= wl[i] <= wl_max_target:
            c_wl.fill = PatternFill(start_color="E9EDF4", end_color="E9EDF4", fill_type="solid")

        for j in range(n_cyc):
            c_val = ws_spec.cell(row=r, column=j + 2, value=float(intens[i, j]))
            c_val.number_format = "0.00E+00"
            c_val.border = thin_border

    row_max_int = data_end_row + 2
    row_lmax = data_end_row + 3
    row_lmax_avg = data_end_row + 4
    row_lmax_sd = data_end_row + 5

    ws_spec.cell(row=row_max_int, column=1, value="Max Intensity (counts)").font = Font(bold=True)
    ws_spec.cell(row=row_lmax, column=1, value="Lambda_max (nm)").font = Font(bold=True, color="1F4E78")
    ws_spec.cell(row=row_lmax_avg, column=1, value="Mean Lambda_max (nm)").font = Font(bold=True, color="1F4E78")
    ws_spec.cell(row=row_lmax_sd, column=1, value="SD Lambda_max (nm)").font = Font(bold=True, color="1F4E78")

    last_col_letter = get_column_letter(n_cyc + 1)
    for j in range(n_cyc):
        col_let = get_column_letter(j + 2)
        c_max = ws_spec.cell(row=row_max_int, column=j + 2)
        c_max.value = f"=MAX({col_let}{data_start_row}:{col_let}{data_end_row})"
        c_max.number_format = "0.00E+00"

        c_lm = ws_spec.cell(row=row_lmax, column=j + 2)
        c_lm.value = (
            f"=INDEX($A${data_start_row}:$A${data_end_row}, "
            f"MATCH(MAX({col_let}{data_start_row}:{col_let}{data_end_row}), "
            f"{col_let}{data_start_row}:{col_let}{data_end_row}, 0))"
        )
        c_lm.number_format = "0.0"
        c_lm.font = Font(bold=True)

    c_avg_lm = ws_spec.cell(row=row_lmax_avg, column=2)
    c_avg_lm.value = f"=AVERAGE(B{row_lmax}:{last_col_letter}{row_lmax})"
    c_avg_lm.number_format = "0.00"
    c_avg_lm.font = Font(bold=True, size=12, color="1F4E78")

    c_sd_lm = ws_spec.cell(row=row_lmax_sd, column=2)
    c_sd_lm.value = f"=STDEV.S(B{row_lmax}:{last_col_letter}{row_lmax})"
    c_sd_lm.number_format = "0.00"

    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    red_font = Font(color="9C0006", bold=True)
    ws_spec.conditional_formatting.add(
        f"B{row_lmax}:{last_col_letter}{row_lmax}",
        CellIsRule(operator="notBetween", formula=["$B$2", "$C$2"], fill=red_fill, font=red_font)
    )

    ws_spec.freeze_panes = "B5"

    ws_kin["A1"] = f"Kinetics ({wl_min_target:.0f} - {wl_max_target:.0f} nm Mean) - {parsed['title']}"
    ws_kin["A1"].font = Font(name="Calibri", size=13, bold=True, color="1F4E78")

    ws_kin["A2"] = "Time Step (min):"
    ws_kin["B2"] = float(dt_min)
    ws_kin["B2"].font = Font(bold=True, color="0000FF")
    ws_kin["B2"].number_format = "0.0"

    ws_kin["D2"] = "Mean Lambda_max (nm):"
    ws_kin["E2"] = f"='1_Spectra_LambdaMax'!B{row_lmax_avg}"
    ws_kin["E2"].font = Font(bold=True, color="1F4E78")
    ws_kin["E2"].number_format = "0.00"

    r_cycle = 4
    r_orig_idx = 5
    r_time = 6
    r_lmax_k = 7
    r_raw = 8
    r_diff = 9
    r_norm = 10
    r_fit = 11

    row_headers = [
        (r_cycle, "Cycle"),
        (r_orig_idx, "Original Cycle Index (0-based)"),
        (r_time, "Time (min)"),
        (r_lmax_k, "Lambda_max (nm)"),
        (r_raw, f"Raw Mean ({wl_min_target:.0f}-{wl_max_target:.0f} nm)"),
        (r_diff, "Raw - Initial Intensity"),
        (r_norm, "Normalised (0-1)")
    ]
    fit_res = parsed.get('fit_result')
    if fit_res is not None:
        row_headers.append((r_fit, f"Fitted ({fit_res['model_name']} on {fit_res['series_type']})"))

    for r_idx, label_txt in row_headers:
        c = ws_kin.cell(row=r_idx, column=1, value=label_txt)
        fill_h = "2F5597" if r_idx in (r_cycle, r_orig_idx, r_time) else ("C55A11" if r_idx == r_fit else "1F4E78")
        style_header_cell(c, fill_hex=fill_h)
        c.alignment = Alignment(horizontal="left", vertical="center")

    for j in range(n_cyc):
        col_idx = j + 2
        col_let = get_column_letter(col_idx)

        c_c = ws_kin.cell(row=r_cycle, column=col_idx, value=labels[j])
        style_header_cell(c_c, fill_hex="2F5597")

        c_oidx = ws_kin.cell(row=r_orig_idx, column=col_idx, value=int(orig_indices[j]))
        c_oidx.number_format = "0"
        c_oidx.alignment = Alignment(horizontal="right")
        c_oidx.font = Font(color="595959")

        c_t = ws_kin.cell(row=r_time, column=col_idx)
        c_t.value = f"={col_let}{r_orig_idx}*$B$2"
        c_t.number_format = "0.0"
        c_t.font = Font(bold=True)
        c_t.alignment = Alignment(horizontal="right")

        c_l = ws_kin.cell(row=r_lmax_k, column=col_idx)
        c_l.value = f"='1_Spectra_LambdaMax'!{col_let}{row_lmax}"
        c_l.number_format = "0.0"

        c_r = ws_kin.cell(row=r_raw, column=col_idx)
        wl_range = f"'1_Spectra_LambdaMax'!$A${data_start_row}:$A${data_end_row}"
        val_range = f"'1_Spectra_LambdaMax'!{col_let}${data_start_row}:{col_let}${data_end_row}"
        c_r.value = (
            f'=SUMIFS({val_range}, {wl_range}, ">="&\'1_Spectra_LambdaMax\'!$B$2, '
            f'{wl_range}, "<="&\'1_Spectra_LambdaMax\'!$C$2)/'
            f'COUNTIFS({wl_range}, ">="&\'1_Spectra_LambdaMax\'!$B$2, '
            f'{wl_range}, "<="&\'1_Spectra_LambdaMax\'!$C$2)'
        )
        c_r.number_format = "0.0"

        c_d = ws_kin.cell(row=r_diff, column=col_idx)
        c_d.value = f"={col_let}{r_raw}-$B${r_raw}"
        c_d.number_format = "0.0"

        c_n = ws_kin.cell(row=r_norm, column=col_idx)
        c_n.value = f"=IFERROR({col_let}{r_diff}/MAX($B${r_diff}:${last_col_letter}${r_diff}), 0)"
        c_n.number_format = "0.0000"
        c_n.font = Font(bold=True)

        if fit_res is not None:
            c_f = ws_kin.cell(row=r_fit, column=col_idx, value=float(fit_res['y_pred'][j]))
            c_f.number_format = "0.0000" if fit_res['series_type'] == "Normalised (0-1)" else "0.0"
            c_f.font = Font(color="C55A11", bold=True)

    chart_start_row = 13
    if fit_res is not None:
        win_txt = ""
        if fit_res.get('t_win_min') is not None or fit_res.get('t_win_max') is not None:
            win_txt = f" | Window: [{fit_res.get('t_win_min', 0):.0f}–{fit_res.get('t_win_max', 'end')}] min"
        ws_kin["A13"] = (
            f"Fit Model: {fit_res['model_name']} | Target: {fit_res['series_type']} | "
            f"R2 = {fit_res['r2']:.4f}{win_txt}"
        )
        ws_kin["A13"].font = Font(bold=True, color="C55A11", size=11)

        ws_kin["A14"] = "Parameter"
        ws_kin["B14"] = "Value"
        ws_kin["C14"] = "Std. Error"
        for col_h in ("A14", "B14", "C14"):
            style_header_cell(ws_kin[col_h], fill_hex="C55A11")

        fixed_idx = fit_res.get('fixed_indices', {})
        r_p = 15
        for idx_p, (p_name, p_val, p_err) in enumerate(
            zip(fit_res['param_names'], fit_res['popt'], fit_res['perr'])
        ):
            lbl_p = f"{p_name} (FIXED)" if idx_p in fixed_idx else p_name
            ws_kin.cell(row=r_p, column=1, value=lbl_p).font = Font(bold=True)
            c_v = ws_kin.cell(row=r_p, column=2, value=p_val)
            c_e = ws_kin.cell(row=r_p, column=3, value=p_err)
            c_v.number_format = "0.0000"
            c_e.number_format = "0.0000"
            r_p += 1

        if not np.isnan(fit_res['derived_t50']):
            ws_kin.cell(row=r_p, column=1, value="Derived t50 (min)").font = Font(bold=True, color="1F4E78")
            c_t50 = ws_kin.cell(row=r_p, column=2, value=fit_res['derived_t50'])
            c_t50.number_format = "0.00"
            r_p += 1
        if not np.isnan(fit_res['derived_tlag']):
            ws_kin.cell(row=r_p, column=1, value="Derived t_lag (min)").font = Font(bold=True, color="1F4E78")
            c_tlag = ws_kin.cell(row=r_p, column=2, value=fit_res['derived_tlag'])
            c_tlag.number_format = "0.00"
            r_p += 1

        chart_start_row = r_p + 2

    x_values = Reference(ws_kin, min_col=2, min_row=r_time, max_col=n_cyc + 1, max_row=r_time)

    def add_kinetic_chart(title_str, y_title, y_num_fmt, data_row, anchor_cell, line_color, overlay_fit=False):
        chart = ScatterChart()
        configure_scatter_chart(
            chart=chart, title_str=title_str, x_title="Time (min)", y_title=y_title,
            x_num_fmt="0", y_num_fmt=y_num_fmt, width=18, height=11, has_legend=overlay_fit
        )

        y_values = Reference(ws_kin, min_col=2, min_row=data_row, max_col=n_cyc + 1, max_row=data_row)
        series = Series(y_values, x_values, title="Measured")
        series.graphicalProperties.line.solidFill = line_color
        series.graphicalProperties.line.width = 22000
        series.marker.symbol = "circle"
        series.marker.size = 5
        series.marker.graphicalProperties.solidFill = line_color
        series.marker.graphicalProperties.line.solidFill = line_color
        chart.series.append(series)

        if overlay_fit and fit_res is not None:
            y_fit = Reference(ws_kin, min_col=2, min_row=r_fit, max_col=n_cyc + 1, max_row=r_fit)
            s_fit = Series(y_fit, x_values, title=f"Fit ({fit_res['model_name']})")
            s_fit.graphicalProperties.line.solidFill = "C00000"
            s_fit.graphicalProperties.line.width = 28000
            chart.series.append(s_fit)

        ws_kin.add_chart(chart, anchor_cell)

    s_type = fit_res['series_type'] if fit_res is not None else ""
    add_kinetic_chart(
        f"1. Raw Intensity ({wl_min_target:.0f} - {wl_max_target:.0f} nm Mean)",
        "Intensity (counts)", "0", r_raw, f"B{chart_start_row}", "1F4E78",
        overlay_fit=(s_type == "Raw Mean (counts)")
    )
    add_kinetic_chart(
        "2. Baseline-Subtracted Intensity (I - I0)",
        "Delta Intensity (counts)", "0", r_diff, f"K{chart_start_row}", "2E75B6",
        overlay_fit=(s_type == "Raw - I0 (counts)")
    )
    add_kinetic_chart(
        "3. Normalised Kinetics (0 - 1)",
        "Normalised Fluorescence (a.u.)", "0.00", r_norm, f"B{chart_start_row + 23}", "548235",
        overlay_fit=(s_type == "Normalised (0-1)")
    )

    ws_kin.freeze_panes = "B4"

    ws_meta["A1"] = "Parameter"
    ws_meta["B1"] = "Value (First Valid Cycle)"
    style_header_cell(ws_meta["A1"])
    style_header_cell(ws_meta["B1"])
    row_m = 2
    for k, v_list in parsed['meta'].items():
        ws_meta.cell(row=row_m, column=1, value=k).font = Font(bold=True)
        ws_meta.cell(row=row_m, column=2, value=v_list[0] if v_list else "")
        row_m += 1

    row_m += 1
    ws_meta.cell(row=row_m, column=1, value="Source File Path").font = Font(bold=True)
    ws_meta.cell(row=row_m, column=2, value=parsed['filepath'])
    row_m += 1
    ws_meta.cell(row=row_m, column=1, value="Column Filter Rule").font = Font(bold=True, color="1F4E78")
    ws_meta.cell(row=row_m, column=2, value=filter_desc)
    row_m += 1
    ws_meta.cell(row=row_m, column=1, value="Included Columns Count").font = Font(bold=True)
    ws_meta.cell(row=row_m, column=2, value=n_cyc)
    row_m += 1
    ws_meta.cell(row=row_m, column=1, value="Skipped / Excluded Headers").font = Font(bold=True, color="9C0006")
    ws_meta.cell(
        row=row_m, column=2,
        value=", ".join(parsed['skipped_labels']) if parsed['skipped_labels'] else "None (all columns matched)"
    )
    row_m += 1
    ws_meta.cell(row=row_m, column=1, value="Removed Outlier Points").font = Font(bold=True, color="9C0006")
    ws_meta.cell(
        row=row_m, column=2,
        value=", ".join(parsed['removed_outliers']) if parsed['removed_outliers'] else "None"
    )

    ws_spec.column_dimensions["A"].width = 24
    for j in range(2, n_cyc + 2):
        ws_spec.column_dimensions[get_column_letter(j)].width = 13

    ws_kin.column_dimensions["A"].width = 34
    for j in range(2, n_cyc + 2):
        ws_kin.column_dimensions[get_column_letter(j)].width = 12

    ws_meta.column_dimensions["A"].width = 30
    ws_meta.column_dimensions["B"].width = 55

    out_path = os.path.join(output_dir, f"{parsed['filename']}_evaluated.xlsx")
    wb.save(out_path)
    return out_path


def create_origin_master_excel(
    all_parsed, dt_min, center_wl, half_width, filter_desc, fit_series_type, fit_model_name, output_dir
):
    wb = openpyxl.Workbook()
    ws_norm = wb.active
    ws_norm.title = "Origin_Normalised"
    ws_diff = wb.create_sheet(title="Origin_Raw_Minus_I0")
    ws_raw = wb.create_sheet(title="Origin_Raw_Mean")
    ws_qc = wb.create_sheet(title="QC_LambdaMax_Summary")

    has_any_fit = any(p.get('fit_result') is not None for p in all_parsed) or (fit_model_name != "None")
    ws_fit_curves = wb.create_sheet(title="Origin_Fitted_Curves") if has_any_fit else None
    ws_fit_summary = wb.create_sheet(title="Fit_Parameters_Summary") if has_any_fit else None

    wl_min_target = center_wl - half_width
    wl_max_target = center_wl + half_width

    processed = []
    max_len = 0
    for p in all_parsed:
        wl = p['wavelengths']
        intens = p['intensities']
        max_idx = np.argmax(intens, axis=0)
        lmax_arr = wl[max_idx]
        max_len = max(max_len, p['n_cycles'])

        processed.append({
            'name': p['filename'],
            'title': p['title'],
            'time': p['time'],
            'raw': p['raw'],
            'diff': p['diff'],
            'norm': p['norm'],
            'lmax_mean': float(np.mean(lmax_arr)),
            'lmax_sd': float(np.std(lmax_arr, ddof=1)) if len(lmax_arr) > 1 else 0.0,
            'lmax_min': float(np.min(lmax_arr)),
            'lmax_max': float(np.max(lmax_arr)),
            'n_cycles': p['n_cycles'],
            'skipped_count': len(p['skipped_labels']),
            'outliers_count': len(p['removed_outliers']),
            'outliers_str': ", ".join(p['removed_outliers']) if p['removed_outliers'] else "-",
            'fit_result': p.get('fit_result'),
            'fit_error': p.get('fit_error'),
        })

    palette = ["1F4E78", "C55A11", "548235", "7030A0", "2E75B6", "BF8F00", "833C0C", "333F4F"]

    def populate_origin_sheet_with_chart(ws, key_name, y_unit, num_fmt, chart_title, y_axis_title, y_axis_fmt):
        for idx, item in enumerate(processed):
            col_x = idx * 2 + 1
            col_y = idx * 2 + 2

            c_x1 = ws.cell(row=1, column=col_x, value="Time")
            c_y1 = ws.cell(row=1, column=col_y, value=item['name'])
            style_header_cell(c_x1, fill_hex="2F5597")
            style_header_cell(c_y1, fill_hex="1F4E78")

            c_x2 = ws.cell(row=2, column=col_x, value="min")
            c_y2 = ws.cell(row=2, column=col_y, value=y_unit)
            c_x2.alignment = Alignment(horizontal="center")
            c_y2.alignment = Alignment(horizontal="center")
            c_x2.font = Font(italic=True, color="333333")
            c_y2.font = Font(italic=True, color="333333")

            qc_str = f"{wl_min_target:.0f}-{wl_max_target:.0f}nm | Lmax={item['lmax_mean']:.1f}+-{item['lmax_sd']:.1f}nm"
            c_x3 = ws.cell(row=3, column=col_x, value=f"dt={dt_min} min")
            c_y3 = ws.cell(row=3, column=col_y, value=qc_str)
            c_x3.font = Font(size=9, color="595959")
            c_y3.font = Font(size=9, color="595959")
            c_x3.alignment = Alignment(horizontal="center")
            c_y3.alignment = Alignment(horizontal="center")

            for r_i in range(item['n_cycles']):
                cx = ws.cell(row=4 + r_i, column=col_x, value=float(item['time'][r_i]))
                cy = ws.cell(row=4 + r_i, column=col_y, value=float(item[key_name][r_i]))
                cx.number_format = "0.0"
                cy.number_format = num_fmt

            ws.column_dimensions[get_column_letter(col_x)].width = 12
            ws.column_dimensions[get_column_letter(col_y)].width = 24

        ws.freeze_panes = "A4"

        chart = ScatterChart()
        configure_scatter_chart(
            chart=chart, title_str=chart_title, x_title="Time (min)", y_title=y_axis_title,
            x_num_fmt="0", y_num_fmt=y_axis_fmt, width=24, height=14, has_legend=True
        )

        for idx, item in enumerate(processed):
            col_x = idx * 2 + 1
            col_y = idx * 2 + 2
            x_ref = Reference(ws, min_col=col_x, min_row=4, max_row=4 + item['n_cycles'] - 1)
            y_ref = Reference(ws, min_col=col_y, min_row=4, max_row=4 + item['n_cycles'] - 1)
            s = Series(y_ref, x_ref, title=item['name'])
            col_hex = palette[idx % len(palette)]
            s.graphicalProperties.line.solidFill = col_hex
            s.graphicalProperties.line.width = 25000
            s.marker.symbol = "circle"
            s.marker.size = 4
            s.marker.graphicalProperties.solidFill = col_hex
            s.marker.graphicalProperties.line.solidFill = col_hex
            chart.series.append(s)

        ws.add_chart(chart, f"A{max_len + 6}")

    populate_origin_sheet_with_chart(
        ws=ws_norm, key_name='norm', y_unit="a.u.", num_fmt="0.0000",
        chart_title=f"Normalised Kinetics Comparison ({wl_min_target:.0f}-{wl_max_target:.0f} nm)",
        y_axis_title="Normalised Fluorescence (a.u.)", y_axis_fmt="0.00"
    )
    populate_origin_sheet_with_chart(
        ws=ws_diff, key_name='diff', y_unit="counts", num_fmt="0.0",
        chart_title=f"Baseline-Subtracted Kinetics Comparison (I - I0, {wl_min_target:.0f}-{wl_max_target:.0f} nm)",
        y_axis_title="Delta Intensity (counts)", y_axis_fmt="0"
    )
    populate_origin_sheet_with_chart(
        ws=ws_raw, key_name='raw', y_unit="counts", num_fmt="0.0",
        chart_title=f"Raw Mean Kinetics Comparison ({wl_min_target:.0f}-{wl_max_target:.0f} nm)",
        y_axis_title="Raw Mean Intensity (counts)", y_axis_fmt="0"
    )

    qc_headers = [
        "Sample / Filename", f"Valid Cycles ({filter_desc})", "Skipped Cols",
        "Dropped Outliers", "Mean Lambda_max (nm)", "SD Lambda_max (nm)",
        "Min Lambda_max (nm)", "Max Lambda_max (nm)",
        f"QC Status ({wl_min_target:.0f}-{wl_max_target:.0f} nm)", "Dropped Outlier Details"
    ]
    for c_i, h_text in enumerate(qc_headers, start=1):
        cell = ws_qc.cell(row=1, column=c_i, value=h_text)
        style_header_cell(cell)

    for idx, item in enumerate(processed, start=2):
        ws_qc.cell(row=idx, column=1, value=item['name']).font = Font(bold=True)
        ws_qc.cell(row=idx, column=2, value=item['n_cycles']).alignment = Alignment(horizontal="center")
        ws_qc.cell(row=idx, column=3, value=item['skipped_count']).alignment = Alignment(horizontal="center")
        ws_qc.cell(row=idx, column=4, value=item['outliers_count']).alignment = Alignment(horizontal="center")

        c_mean = ws_qc.cell(row=idx, column=5, value=item['lmax_mean'])
        c_mean.number_format = "0.00"
        c_mean.font = Font(bold=True)

        ws_qc.cell(row=idx, column=6, value=item['lmax_sd']).number_format = "0.00"
        ws_qc.cell(row=idx, column=7, value=item['lmax_min']).number_format = "0.0"
        ws_qc.cell(row=idx, column=8, value=item['lmax_max']).number_format = "0.0"

        in_range = (wl_min_target <= item['lmax_min']) and (item['lmax_max'] <= wl_max_target)
        status_cell = ws_qc.cell(
            row=idx, column=9,
            value="OK (within window)" if in_range else "WARNING: peak shift detected!"
        )
        if in_range:
            status_cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            status_cell.font = Font(color="006100", bold=True)
        else:
            status_cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            status_cell.font = Font(color="9C0006", bold=True)

        ws_qc.cell(row=idx, column=10, value=item['outliers_str'])

    widths_qc = [30, 22, 14, 16, 22, 20, 20, 20, 30, 40]
    for i, w in enumerate(widths_qc, start=1):
        ws_qc.column_dimensions[get_column_letter(i)].width = w

    if has_any_fit and ws_fit_curves is not None and ws_fit_summary is not None:
        y_unit_fit = "a.u." if fit_series_type == "Normalised (0-1)" else "counts"
        num_fmt_fit = "0.0000" if fit_series_type == "Normalised (0-1)" else "0.0"

        for idx, item in enumerate(processed):
            col_x = idx * 2 + 1
            col_y = idx * 2 + 2
            fr = item['fit_result']

            c_x1 = ws_fit_curves.cell(row=1, column=col_x, value="Time")
            c_y1 = ws_fit_curves.cell(row=1, column=col_y, value=f"{item['name']}_fit")
            style_header_cell(c_x1, fill_hex="833C0C")
            style_header_cell(c_y1, fill_hex="C55A11")

            ws_fit_curves.cell(row=2, column=col_x, value="min").alignment = Alignment(horizontal="center")
            ws_fit_curves.cell(row=2, column=col_y, value=y_unit_fit).alignment = Alignment(horizontal="center")

            info_txt = f"{fr['model_name']} | R2={fr['r2']:.4f}" if fr else "No fit"
            c_x3 = ws_fit_curves.cell(row=3, column=col_x, value=fit_series_type)
            c_y3 = ws_fit_curves.cell(row=3, column=col_y, value=info_txt)
            c_x3.font = Font(size=9, color="595959")
            c_y3.font = Font(size=9, color="595959")

            if fr is not None:
                for r_i in range(item['n_cycles']):
                    cx = ws_fit_curves.cell(row=4 + r_i, column=col_x, value=float(item['time'][r_i]))
                    cy = ws_fit_curves.cell(row=4 + r_i, column=col_y, value=float(fr['y_pred'][r_i]))
                    cx.number_format = "0.0"
                    cy.number_format = num_fmt_fit

            ws_fit_curves.column_dimensions[get_column_letter(col_x)].width = 14
            ws_fit_curves.column_dimensions[get_column_letter(col_y)].width = 24

        ws_fit_curves.freeze_panes = "A4"

        active_model = fit_model_name
        if active_model == "None":
            for it in processed:
                if it['fit_result'] is not None:
                    active_model = it['fit_result']['model_name']
                    break

        used_models = []
        for it in processed:
            if it['fit_result'] is not None and it['fit_result']['model_name'] not in used_models:
                used_models.append(it['fit_result']['model_name'])

        if len(used_models) <= 1:
            model_spec = FIT_MODELS.get(active_model)
            p_names = model_spec["param_names"] if model_spec else []
            sum_headers = ["Sample / Filename", "Model", "Target Series", "R2", "Derived t50 (min)", "Derived t_lag (min)"]
            for pn in p_names:
                sum_headers.extend([pn, f"SE ({pn})"])
            sum_headers.append("Fit Status")

            for c_i, h_txt in enumerate(sum_headers, start=1):
                style_header_cell(ws_fit_summary.cell(row=1, column=c_i, value=h_txt), fill_hex="C55A11")

            for row_idx, item in enumerate(processed, start=2):
                fr = item['fit_result']
                ws_fit_summary.cell(row=row_idx, column=1, value=item['name']).font = Font(bold=True)
                ws_fit_summary.cell(row=row_idx, column=2, value=fr['model_name'] if fr else active_model)
                ws_fit_summary.cell(row=row_idx, column=3, value=fr['series_type'] if fr else fit_series_type)

                if fr is not None:
                    c_r2 = ws_fit_summary.cell(row=row_idx, column=4, value=fr['r2'])
                    c_r2.number_format = "0.0000"
                    c_r2.font = Font(bold=True)

                    if not np.isnan(fr['derived_t50']):
                        c_t50 = ws_fit_summary.cell(row=row_idx, column=5, value=fr['derived_t50'])
                        c_t50.number_format = "0.00"
                    if not np.isnan(fr['derived_tlag']):
                        c_tlag = ws_fit_summary.cell(row=row_idx, column=6, value=fr['derived_tlag'])
                        c_tlag.number_format = "0.00"

                    col_ptr = 7
                    for pv, pe in zip(fr['popt'], fr['perr']):
                        cv = ws_fit_summary.cell(row=row_idx, column=col_ptr, value=pv)
                        ce = ws_fit_summary.cell(row=row_idx, column=col_ptr + 1, value=pe)
                        cv.number_format = "0.0000"
                        ce.number_format = "0.0000"
                        col_ptr += 2

                    st_cell = ws_fit_summary.cell(row=row_idx, column=col_ptr, value="Converged")
                    st_cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                    st_cell.font = Font(color="006100", bold=True)
                else:
                    col_status = 7 + 2 * len(p_names)
                    st_cell = ws_fit_summary.cell(
                        row=row_idx, column=col_status,
                        value=f"Failed: {item['fit_error']}" if item['fit_error'] else "Not fitted"
                    )
                    st_cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                    st_cell.font = Font(color="9C0006")
        else:
            sum_headers = [
                "Sample / Filename", "Model", "Target Series", "R2",
                "Derived t50 (min)", "Derived t_lag (min)", "Fitted Parameters (Value ± SE)", "Fit Status"
            ]
            for c_i, h_txt in enumerate(sum_headers, start=1):
                style_header_cell(ws_fit_summary.cell(row=1, column=c_i, value=h_txt), fill_hex="C55A11")

            for row_idx, item in enumerate(processed, start=2):
                fr = item['fit_result']
                ws_fit_summary.cell(row=row_idx, column=1, value=item['name']).font = Font(bold=True)
                ws_fit_summary.cell(row=row_idx, column=2, value=fr['model_name'] if fr else "-")
                ws_fit_summary.cell(row=row_idx, column=3, value=fr['series_type'] if fr else fit_series_type)

                if fr is not None:
                    c_r2 = ws_fit_summary.cell(row=row_idx, column=4, value=fr['r2'])
                    c_r2.number_format = "0.0000"
                    c_r2.font = Font(bold=True)
                    if not np.isnan(fr['derived_t50']):
                        c_t50 = ws_fit_summary.cell(row=row_idx, column=5, value=fr['derived_t50'])
                        c_t50.number_format = "0.00"
                    if not np.isnan(fr['derived_tlag']):
                        c_tlag = ws_fit_summary.cell(row=row_idx, column=6, value=fr['derived_tlag'])
                        c_tlag.number_format = "0.00"

                    fixed_idx = fr.get('fixed_indices', {})
                    p_str_parts = []
                    for idx_p, (pn, pv, pe) in enumerate(zip(fr['param_names'], fr['popt'], fr['perr'])):
                        if idx_p in fixed_idx:
                            p_str_parts.append(f"{pn}={pv:.4g} [FIXED]")
                        else:
                            p_str_parts.append(f"{pn}={pv:.4g}±{pe:.3g}")
                    ws_fit_summary.cell(row=row_idx, column=7, value="; ".join(p_str_parts))

                    st_cell = ws_fit_summary.cell(row=row_idx, column=8, value="Converged")
                    st_cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                    st_cell.font = Font(color="006100", bold=True)
                else:
                    st_cell = ws_fit_summary.cell(
                        row=row_idx, column=8,
                        value=f"Failed: {item['fit_error']}" if item['fit_error'] else "Not fitted"
                    )
                    st_cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                    st_cell.font = Font(color="9C0006")

        for c_i in range(1, len(sum_headers) + 1):
            ws_fit_summary.column_dimensions[get_column_letter(c_i)].width = 22
        if len(used_models) > 1:
            ws_fit_summary.column_dimensions[get_column_letter(7)].width = 58

    master_path = os.path.join(output_dir, "Fast_Kinetics_ORIGIN_Master.xlsx")
    wb.save(master_path)
    return master_path


# =============================================================================
# MODEL DOCUMENTATION POPUP WINDOW
# =============================================================================

class ModelInfoDialog(tk.Toplevel):
    def __init__(self, parent, initial_model_name):
        super().__init__(parent)
        self.title(f"{APP_TITLE} — Kinetic Fitting Functions Guide")
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        self.geometry(f"{min(920, int(sw * 0.90))}x{min(720, int(sh * 0.85))}")
        self.minsize(760, 520)
        self.transient(parent)

        model_names = list(FIT_MODELS.keys())
        start_name = initial_model_name if initial_model_name in FIT_MODELS else model_names[0]
        self.var_selected = tk.StringVar(value=start_name)

        btn_close = ttk.Button(self, text="Close Guide", command=self.destroy, cursor="hand2", style="Primary.TButton")
        btn_close.pack(side=tk.BOTTOM, pady=(0, 10))

        top_bar = ttk.Frame(self, padding=(14, 10, 14, 6))
        top_bar.pack(fill=tk.X)

        ttk.Label(top_bar, text="Select Kinetic Function:", font=("Segoe UI", 11, "bold")).pack(side=tk.LEFT, padx=(0, 8))
        cb = ttk.Combobox(
            top_bar, textvariable=self.var_selected, values=model_names, state="readonly", width=34, font=("Segoe UI", 10)
        )
        cb.pack(side=tk.LEFT)
        cb.bind("<<ComboboxSelected>>", lambda _e: self.render_model())

        eq_frame = ttk.LabelFrame(self, text=" Mathematical Formula ", padding=4)
        eq_frame.pack(fill=tk.X, padx=14, pady=(0, 6))

        self.fig_eq = Figure(figsize=(8.6, 1.35), dpi=100)
        self.ax_eq = self.fig_eq.add_subplot(111)
        self.canvas_eq = FigureCanvasTkAgg(self.fig_eq, master=eq_frame)
        self.canvas_eq.get_tk_widget().pack(fill=tk.X, expand=True)

        mid_frame = ttk.Frame(self)
        mid_frame.pack(fill=tk.BOTH, expand=True, padx=14, pady=(0, 8))

        plot_frame = ttk.LabelFrame(mid_frame, text=" Characteristic Curve Shape ", padding=6)
        plot_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))

        self.fig_plot = Figure(figsize=(4.4, 3.6), dpi=100)
        self.ax_plot = self.fig_plot.add_subplot(111)
        self.canvas_plot = FigureCanvasTkAgg(self.fig_plot, master=plot_frame)
        self.canvas_plot.get_tk_widget().pack(fill=tk.BOTH, expand=True)

        text_frame = ttk.LabelFrame(mid_frame, text=" Parameter Definitions & Application Scope ", padding=6)
        text_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(6, 0))

        self.txt_info = tk.Text(
            text_frame, wrap=tk.WORD, font=("Segoe UI", 10), width=46,
            bg="#FAFAFA", relief=tk.FLAT, padx=10, pady=8, spacing1=2, spacing3=4
        )
        sb = ttk.Scrollbar(text_frame, orient=tk.VERTICAL, command=self.txt_info.yview)
        self.txt_info.configure(yscrollcommand=sb.set)
        self.txt_info.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        self.txt_info.tag_configure("heading", font=("Segoe UI", 11, "bold"), foreground="#1F4E78")
        self.txt_info.tag_configure("mono", font=("Consolas", 10, "bold"), foreground="#833C0C")
        self.txt_info.tag_configure("body", font=("Segoe UI", 10), foreground="#1A1A1A")

        self.render_model()

    def render_model(self):
        name = self.var_selected.get()
        spec = FIT_MODELS[name]

        self.ax_eq.clear()
        self.ax_eq.set_axis_off()
        self.fig_eq.patch.set_facecolor("#FFFDF8")
        self.ax_eq.text(
            0.5, 0.52, spec["latex_eq"],
            fontsize=21, color="#1F4E78", ha="center", va="center", transform=self.ax_eq.transAxes
        )
        self.fig_eq.subplots_adjust(left=0.01, right=0.99, top=0.95, bottom=0.05)
        self.canvas_eq.draw_idle()

        self.ax_plot.clear()
        t_s = spec["sample_t"]
        y_s = spec["func"](t_s, *spec["sample_params"])
        self.ax_plot.plot(t_s, y_s, color="#1F4E78", linewidth=2.3)

        if name in ("Boltzmann Sigmoid (Origin)", "4-Param Power-Law Logistic", "Boltzmann + Linear Drift"):
            t50_val = spec["sample_params"][2] if name != "Boltzmann + Linear Drift" else spec["sample_params"][4]
            y50_val = float(spec["func"](np.array([t50_val]), *spec["sample_params"])[0])
            self.ax_plot.axvline(t50_val, color="#C55A11", linestyle="--", linewidth=1.3)
            self.ax_plot.scatter([t50_val], [y50_val], color="#C55A11", zorder=4, s=50)
            self.ax_plot.annotate(
                f"t50 = {t50_val:.0f} min",
                xy=(t50_val, y50_val),
                xytext=(t50_val + 22, y50_val - 0.14 * (np.max(y_s) - np.min(y_s))),
                arrowprops=dict(arrowstyle="->", color="#C55A11", lw=1.1),
                fontsize=9, fontweight="bold", color="#C55A11"
            )

        self.ax_plot.set_title(name, fontsize=11, fontweight="bold", color="#1F4E78")
        self.ax_plot.set_xlabel("Time (min)", fontsize=10)
        self.ax_plot.set_ylabel("Fluorescence Intensity", fontsize=10)
        self.ax_plot.grid(True, linestyle="--", alpha=0.4)
        self.fig_plot.subplots_adjust(left=0.16, right=0.96, top=0.90, bottom=0.14)
        self.canvas_plot.draw_idle()

        self.txt_info.configure(state=tk.NORMAL)
        self.txt_info.delete("1.0", tk.END)
        self.txt_info.insert(tk.END, "1. Equation (OriginPro / Plain Text Form):\n", "heading")
        self.txt_info.insert(tk.END, f"{spec['text_eq']}\n\n", "mono")
        self.txt_info.insert(tk.END, "2. Detailed Parameter Definitions:\n", "heading")
        self.txt_info.insert(tk.END, f"{spec['param_desc']}\n\n", "body")
        self.txt_info.insert(tk.END, "3. Application Scope (When to Use):\n", "heading")
        self.txt_info.insert(tk.END, f"{spec['when_to_use']}\n", "body")
        self.txt_info.configure(state=tk.DISABLED)


# =============================================================================
# DEDICATED CURVE FITTING WORKSPACE POPUP WINDOW
# =============================================================================

class CurveFittingWindow(tk.Toplevel):
    def __init__(self, parent_app):
        super().__init__(parent_app.root)
        self.app = parent_app
        self.title(f"{APP_TITLE} — Kinetic Curve Fitting Studio")
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        self.geometry(f"{min(1240, int(sw * 0.92))}x{min(780, int(sh * 0.86))}")
        self.minsize(960, 560)
        self.transient(parent_app.root)

        self.var_series = self.app.var_fit_series
        self.var_model = self.app.var_fit_model
        self.var_overlay_all = tk.BooleanVar(value=False)

        self.var_use_window = tk.BooleanVar(value=False)
        self.var_t_start = tk.StringVar(value="0.0")
        self.var_t_end = tk.StringVar(value="1200.0")

        self.var_fix_i0 = tk.BooleanVar(value=False)
        self.var_val_i0 = tk.StringVar(value="0.0")

        self.var_fix_isat = tk.BooleanVar(value=False)
        self.var_val_isat = tk.StringVar(value="1.0")

        self.var_fit_status = tk.StringVar(value="Select a function and click 'Fit Current Curve' or 'Fit All Loaded Files'.")

        self._build_ui()
        self._sync_sample_list()
        self._on_model_ui_update()
        self.redraw_fit_plots()

    def _build_ui(self):
        ttk.Label(
            self, textvariable=self.var_fit_status, relief=tk.SUNKEN, anchor="w", padding=(8, 4)
        ).pack(fill=tk.X, side=tk.BOTTOM)

        main_f = ttk.Frame(self, padding=10)
        main_f.pack(fill=tk.BOTH, expand=True)

        left_col = ttk.Frame(main_f, width=380)
        left_col.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        left_col.pack_propagate(False)

        lf_sample = create_info_labelframe(left_col, "1. Active Sample & Plot Mode", "fit_studio_sample", padding=8)
        lf_sample.pack(fill=tk.X, pady=(0, 8))

        self.cb_samples = ttk.Combobox(lf_sample, state="readonly", width=38)
        self.cb_samples.pack(fill=tk.X, pady=(0, 6))
        self.cb_samples.bind("<<ComboboxSelected>>", self._on_sample_changed)

        chk_overlay = ttk.Checkbutton(
            lf_sample,
            text="Overlay all loaded curves & fits on main plot",
            variable=self.var_overlay_all,
            command=self.redraw_fit_plots
        )
        chk_overlay.pack(anchor="w")

        lf_model = create_info_labelframe(
            left_col,
            "2. Target Series & Kinetic Model",
            "fit_studio_model",
            padding=8
        )
        lf_model.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(lf_model, text="Target Data Series:").pack(anchor="w")
        cb_ser = ttk.Combobox(
            lf_model, textvariable=self.var_series, values=SERIES_OPTIONS, state="readonly"
        )
        cb_ser.pack(fill=tk.X, pady=(2, 8))
        cb_ser.bind("<<ComboboxSelected>>", lambda _e: self._on_series_changed())

        ttk.Label(lf_model, text="Fitting Function:").pack(anchor="w")
        model_row = ttk.Frame(lf_model)
        model_row.pack(fill=tk.X, pady=(2, 4))

        model_choices = ["None"] + list(FIT_MODELS.keys())
        cb_mod = ttk.Combobox(
            model_row, textvariable=self.var_model, values=model_choices, state="readonly"
        )
        cb_mod.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))
        cb_mod.bind("<<ComboboxSelected>>", lambda _e: self._on_model_ui_update())

        btn_info = ttk.Button(model_row, text="ℹ Info / Equation", command=lambda: ModelInfoDialog(self, self.var_model.get()), cursor="hand2", style="Secondary.TButton")
        btn_info.pack(side=tk.RIGHT)

        lf_win = create_info_labelframe(left_col, "3. Optional Fitting Time Window", "fit_studio_window", padding=8)
        lf_win.pack(fill=tk.X, pady=(0, 8))

        chk_win = ttk.Checkbutton(
            lf_win,
            text="Restrict fit to time interval (min):",
            variable=self.var_use_window,
            command=self._toggle_window_inputs
        )
        chk_win.pack(anchor="w", pady=(0, 4))

        win_inputs = ttk.Frame(lf_win)
        win_inputs.pack(fill=tk.X)
        ttk.Label(win_inputs, text="Start (t_min):").pack(side=tk.LEFT)
        self.ent_t_start = ttk.Entry(win_inputs, textvariable=self.var_t_start, width=8, state=tk.DISABLED)
        self.ent_t_start.pack(side=tk.LEFT, padx=(4, 12))

        ttk.Label(win_inputs, text="End (t_max):").pack(side=tk.LEFT)
        self.ent_t_end = ttk.Entry(win_inputs, textvariable=self.var_t_end, width=8, state=tk.DISABLED)
        self.ent_t_end.pack(side=tk.LEFT, padx=(4, 0))

        lf_fix = create_info_labelframe(left_col, "4. Parameter Constraints (Fix I0 / Isat)", "fit_studio_constraints", padding=8)
        lf_fix.pack(fill=tk.X, pady=(0, 8))

        row_i0 = ttk.Frame(lf_fix)
        row_i0.pack(fill=tk.X, pady=(0, 4))
        self.chk_i0 = ttk.Checkbutton(
            row_i0, text="Fix I0 =", variable=self.var_fix_i0, command=self._toggle_fix_inputs
        )
        self.chk_i0.pack(side=tk.LEFT)
        self.ent_i0 = ttk.Entry(row_i0, textvariable=self.var_val_i0, width=10, state=tk.DISABLED)
        self.ent_i0.pack(side=tk.LEFT, padx=(6, 0))

        row_isat = ttk.Frame(lf_fix)
        row_isat.pack(fill=tk.X)
        self.chk_isat = ttk.Checkbutton(
            row_isat, text="Fix Isat =", variable=self.var_fix_isat, command=self._toggle_fix_inputs
        )
        self.chk_isat.pack(side=tk.LEFT)
        self.ent_isat = ttk.Entry(row_isat, textvariable=self.var_val_isat, width=10, state=tk.DISABLED)
        self.ent_isat.pack(side=tk.LEFT, padx=(6, 0))

        act_frame = ttk.Frame(left_col)
        act_frame.pack(fill=tk.X, pady=(0, 6))

        btn_fit_cur = ttk.Button(act_frame, text="Fit Current Curve", command=self.on_fit_current, cursor="hand2", style="Accent.TButton")
        btn_fit_cur.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 4))

        btn_fit_all = ttk.Button(act_frame, text="Fit All Loaded Files", command=self.on_fit_all, cursor="hand2", style="Primary.TButton")
        btn_fit_all.pack(side=tk.RIGHT, fill=tk.X, expand=True, padx=(4, 0))

        btn_export_code = ttk.Button(left_col, text="💾 Export Plot as Editable Python (.py) / LaTeX (.tex)", command=self._on_export_studio_plot, cursor="hand2", style="Success.TButton")
        btn_export_code.pack(fill=tk.X, pady=(0, 8))

        lf_res = create_info_labelframe(left_col, "5. Active Sample Fit Parameters", "fit_studio_params", padding=6)
        lf_res.pack(fill=tk.BOTH, expand=True)

        self.tree_params = ttk.Treeview(
            lf_res, columns=("param", "val", "err"), show="headings", height=7
        )
        self.tree_params.heading("param", text="Parameter")
        self.tree_params.heading("val", text="Value")
        self.tree_params.heading("err", text="Std. Error")

        self.tree_params.column("param", width=135, anchor="w")
        self.tree_params.column("val", width=95, anchor="e")
        self.tree_params.column("err", width=90, anchor="e")
        self.tree_params.pack(fill=tk.BOTH, expand=True)

        right_col = create_info_labelframe(
            main_f, "Fitted Kinetic Curve & Residuals (Measured − Fitted)", "fit_studio_plot", padding=6
        )
        right_col.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        tb_frame = ttk.Frame(right_col)
        tb_frame.pack(fill=tk.X, side=tk.BOTTOM)

        self.fig = Figure(figsize=(7.6, 6.2), dpi=100)
        gs = GridSpec(2, 1, height_ratios=[3.2, 1.15], hspace=0.14, figure=self.fig)
        self.ax_main = self.fig.add_subplot(gs[0])
        self.ax_resid = self.fig.add_subplot(gs[1], sharex=self.ax_main)

        self.canvas = FigureCanvasTkAgg(self.fig, master=right_col)
        self.canvas.draw()
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

        self.toolbar = NavigationToolbar2Tk(self.canvas, tb_frame)
        self.toolbar.update()

    def _on_export_studio_plot(self):
        if self.var_overlay_all.get():
            indices = list(range(len(self.app.items)))
        else:
            idx = self.cb_samples.current()
            indices = [idx] if 0 <= idx < len(self.app.items) else []
        self.app.export_plot_code_dialog(override_indices=indices, parent_win=self)

    def _sync_sample_list(self):
        names = [f"{i+1}. {it['filename']}" for i, it in enumerate(self.app.items)]
        self.cb_samples["values"] = names
        if names:
            idx = self.app.active_item_idx if self.app.active_item_idx is not None else 0
            idx = min(max(idx, 0), len(names) - 1)
            self.cb_samples.current(idx)
            self._auto_fill_time_bounds(idx)

    def _auto_fill_time_bounds(self, idx):
        if not (0 <= idx < len(self.app.items)):
            return
        try:
            dt_min, _, _ = self.app.get_numeric_params()
            n_cyc = self.app.items[idx]['n_cycles']
            self.var_t_start.set("0.0")
            self.var_t_end.set(f"{(n_cyc - 1) * dt_min:.1f}")
        except Exception:
            pass

    def _on_sample_changed(self, _event=None):
        idx = self.cb_samples.current()
        if 0 <= idx < len(self.app.items):
            self.app.refresh_file_list(select_indices=[idx])
            self._auto_fill_time_bounds(idx)
            self.redraw_fit_plots()

    def _on_series_changed(self):
        if self.var_series.get() == "Normalised (0-1)":
            self.var_val_i0.set("0.0")
            self.var_val_isat.set("1.0")
        elif self.var_series.get() == "Raw - I0 (counts)":
            self.var_val_i0.set("0.0")
        self.app.refresh_current_file_view(rebuild_table=True)
        self.redraw_fit_plots()

    def _on_model_ui_update(self):
        m_name = self.var_model.get()
        spec = FIT_MODELS.get(m_name)
        fixable = spec.get("fixable_indices", {}) if spec else {}

        self.chk_i0.configure(state=tk.NORMAL if "I0" in fixable else tk.DISABLED)
        if "I0" not in fixable:
            self.var_fix_i0.set(False)

        self.chk_isat.configure(state=tk.NORMAL if "Isat" in fixable else tk.DISABLED)
        if "Isat" not in fixable:
            self.var_fix_isat.set(False)

        self._toggle_fix_inputs()
        self.redraw_fit_plots()

    def _toggle_window_inputs(self):
        st = tk.NORMAL if self.var_use_window.get() else tk.DISABLED
        self.ent_t_start.configure(state=st)
        self.ent_t_end.configure(state=st)

    def _toggle_fix_inputs(self):
        self.ent_i0.configure(state=tk.NORMAL if self.var_fix_i0.get() else tk.DISABLED)
        self.ent_isat.configure(state=tk.NORMAL if self.var_fix_isat.get() else tk.DISABLED)

    def get_fit_kwargs(self):
        t_win_min = None
        t_win_max = None
        if self.var_use_window.get():
            try:
                t_win_min = float(self.var_t_start.get().strip().replace(",", "."))
                t_win_max = float(self.var_t_end.get().strip().replace(",", "."))
            except ValueError:
                raise ValueError("Time window Start and End must be valid numbers.")
            if t_win_max <= t_win_min:
                raise ValueError("End time (t_max) must be greater than Start time (t_min).")

        fix_i0 = None
        if self.var_fix_i0.get():
            try:
                fix_i0 = float(self.var_val_i0.get().strip().replace(",", "."))
            except ValueError:
                raise ValueError("Fixed I0 value must be a valid number.")

        fix_isat = None
        if self.var_fix_isat.get():
            try:
                fix_isat = float(self.var_val_isat.get().strip().replace(",", "."))
            except ValueError:
                raise ValueError("Fixed Isat value must be a valid number.")

        return {
            "t_win_min": t_win_min,
            "t_win_max": t_win_max,
            "fix_i0": fix_i0,
            "fix_isat": fix_isat,
        }

    def on_fit_current(self):
        idx = self.cb_samples.current()
        if not (0 <= idx < len(self.app.items)):
            return
        if self.var_model.get() == "None":
            messagebox.showinfo("Select Function", "Choose a kinetic fitting function first.", parent=self)
            return
        try:
            kw = self.get_fit_kwargs()
            self.app.last_fit_kwargs = kw
            self.app._fit_single_item(idx, fit_kwargs=kw)
        except ValueError as e:
            messagebox.showerror("Invalid Fit Settings", str(e), parent=self)
            return

        it = self.app.items[idx]
        self.app._update_all_file_row_counts()
        self.app.refresh_current_file_view(rebuild_table=False)
        self.redraw_fit_plots()

        if it['fit_result'] is not None:
            self.var_fit_status.set(
                f"Converged: '{it['filename']}' | Model: {it['fit_result']['model_name']} | "
                f"R² = {it['fit_result']['r2']:.4f}"
            )
        else:
            self.var_fit_status.set(f"Fit failed for '{it['filename']}': {it['fit_error']}")

    def on_fit_all(self):
        if not self.app.items:
            return
        if self.var_model.get() == "None":
            messagebox.showinfo("Select Function", "Choose a kinetic fitting function first.", parent=self)
            return
        try:
            kw = self.get_fit_kwargs()
            self.app.last_fit_kwargs = kw
            self.app.get_numeric_params()
        except ValueError as e:
            messagebox.showerror("Invalid Fit Settings", str(e), parent=self)
            return

        ok_cnt = 0
        for idx in range(len(self.app.items)):
            self.app._fit_single_item(idx, fit_kwargs=kw)
            if self.app.items[idx]['fit_result'] is not None:
                ok_cnt += 1

        self.app._update_all_file_row_counts()
        self.app.refresh_current_file_view(rebuild_table=False)
        self.redraw_fit_plots()
        self.var_fit_status.set(
            f"Batch fit complete: {ok_cnt}/{len(self.app.items)} curve(s) converged ({self.var_model.get()})."
        )

    def redraw_fit_plots(self):
        for r in self.tree_params.get_children():
            self.tree_params.delete(r)

        self.ax_main.clear()
        self.ax_resid.clear()

        idx = self.cb_samples.current()
        if not (0 <= idx < len(self.app.items)):
            self.canvas.draw_idle()
            return

        try:
            dt_min, center_wl, half_width = self.app.get_numeric_params()
        except ValueError:
            return

        series_type = self.var_series.get()
        _, y_label, _ = compute_series_values(np.array([0.0, 1.0]), series_type)

        if self.var_overlay_all.get():
            for item_i, it_o in enumerate(self.app.items):
                wl_o = it_o['wavelengths']
                intens_o = it_o['intensities']
                n_cyc_o = it_o['n_cycles']
                keep_o = [k for k in range(n_cyc_o) if k not in it_o['dropped_set']]
                m_o = (wl_o >= center_wl - half_width) & (wl_o <= center_wl + half_width)
                if not np.any(m_o) or not keep_o:
                    continue

                raw_o = np.mean(intens_o[m_o, :][:, keep_o], axis=0)
                t_o = np.array(keep_o, dtype=float) * dt_min
                y_o, _, _ = compute_series_values(raw_o, series_type)
                col_hex = MULTI_CURVE_COLORS[item_i % len(MULTI_CURVE_COLORS)]

                fr_o = it_o.get('fit_result')
                has_fit_o = (fr_o is not None and fr_o.get('series_type') == series_type)

                self.ax_main.scatter(
                    t_o, y_o, color=col_hex, s=22, alpha=0.75, zorder=2,
                    label=None if has_fit_o else it_o['filename']
                )
                if has_fit_o:
                    spec_o = FIT_MODELS[fr_o['model_name']]
                    t_win_o = fr_o['t_win']
                    t_dense_o = np.linspace(float(np.min(t_win_o)), float(np.max(t_win_o)), 250)
                    y_dense_o = spec_o["func"](t_dense_o, *fr_o['popt'])
                    short_mod = fr_o['model_name'].split()[0]
                    self.ax_main.plot(
                        t_dense_o, y_dense_o, color=col_hex, linewidth=2.0, zorder=3,
                        label=f"{it_o['filename']} [{short_mod}, R²={fr_o['r2']:.3f}]"
                    )
                else:
                    self.ax_main.plot(t_o, y_o, color=col_hex, linewidth=1.2, alpha=0.6)

            self.ax_main.set_title(
                f"All Loaded Curves Overlay ({len(self.app.items)} files) — {series_type}",
                fontsize=11, fontweight="bold", color="#1F4E78"
            )
            self.ax_main.set_ylabel(y_label, fontsize=10)
            self.ax_main.grid(True, linestyle="--", alpha=0.4)
            self.ax_main.legend(loc="best", fontsize=8)
        else:
            it = self.app.items[idx]
            wl = it['wavelengths']
            intens = it['intensities']
            n_cyc = it['n_cycles']
            dropped = it['dropped_set']
            keep_idx = [i for i in range(n_cyc) if i not in dropped]
            mask = (wl >= center_wl - half_width) & (wl <= center_wl + half_width)

            if not np.any(mask) or not keep_idx:
                self.canvas.draw_idle()
                return

            raw_kept = np.mean(intens[mask, :][:, keep_idx], axis=0)
            t_kept = np.array(keep_idx, dtype=float) * dt_min
            y_kept, y_label, _ = compute_series_values(raw_kept, series_type)

            self.ax_main.scatter(
                t_kept, y_kept, color="#1F4E78", s=36, zorder=3, label="Measured (Kept points)"
            )

            if self.var_use_window.get():
                try:
                    tw0 = float(self.var_t_start.get().strip().replace(",", "."))
                    tw1 = float(self.var_t_end.get().strip().replace(",", "."))
                    self.ax_main.axvspan(tw0, tw1, color="#E9EDF4", alpha=0.55, zorder=1, label="Active fit window")
                    self.ax_resid.axvspan(tw0, tw1, color="#E9EDF4", alpha=0.55, zorder=1)
                except ValueError:
                    pass

            fr = it.get('fit_result')
            if fr is not None and fr.get('series_type') == series_type:
                spec = FIT_MODELS[fr['model_name']]
                t_win = fr['t_win']
                t_dense = np.linspace(float(np.min(t_win)), float(np.max(t_win)), 300)
                y_dense = spec["func"](t_dense, *fr['popt'])
                self.ax_main.plot(
                    t_dense, y_dense, color="#C55A11", linewidth=2.3, zorder=4,
                    label=f"Fit: {fr['model_name']} (R²={fr['r2']:.4f})"
                )

            self.ax_main.set_title(
                f"{it['filename']} — {series_type}", fontsize=11, fontweight="bold", color="#1F4E78"
            )
            self.ax_main.set_ylabel(y_label, fontsize=10)
            self.ax_main.grid(True, linestyle="--", alpha=0.4)
            self.ax_main.legend(loc="best", fontsize=9)

        it_active = self.app.items[idx]
        fr_act = it_active.get('fit_result')
        if fr_act is not None and fr_act.get('series_type') == series_type:
            t_win = fr_act['t_win']
            resid = fr_act['residuals_win']
            self.ax_resid.axhline(0.0, color="#595959", linestyle="--", linewidth=1.0)
            self.ax_resid.scatter(t_win, resid, color="#C55A11", s=24, zorder=3)
            self.ax_resid.plot(t_win, resid, color="#C55A11", linewidth=0.9, alpha=0.6)

            self.tree_params.insert("", tk.END, values=("Model", fr_act['model_name'], "-"))
            self.tree_params.insert("", tk.END, values=("R² (Goodness)", f"{fr_act['r2']:.5f}", "-"))
            fixed_idx = fr_act.get('fixed_indices', {})
            for p_i, (pn, pv, pe) in enumerate(zip(fr_act['param_names'], fr_act['popt'], fr_act['perr'])):
                is_fix = p_i in fixed_idx
                self.tree_params.insert(
                    "", tk.END,
                    values=(
                        f"{pn} [FIXED]" if is_fix else pn,
                        f"{pv:.5g}",
                        "FIXED" if is_fix else f"± {pe:.3g}"
                    )
                )
            if not np.isnan(fr_act['derived_t50']):
                self.tree_params.insert("", tk.END, values=("Derived t50 (min)", f"{fr_act['derived_t50']:.2f}", "-"))
            if not np.isnan(fr_act['derived_tlag']):
                self.tree_params.insert("", tk.END, values=("Derived t_lag (min)", f"{fr_act['derived_tlag']:.2f}", "-"))
        else:
            self.ax_resid.axhline(0.0, color="#888888", linestyle="--", linewidth=0.9)

        self.ax_resid.set_ylabel(f"Resid. ({it_active['filename']})", fontsize=8)
        self.ax_resid.set_xlabel("Time (min)", fontsize=10)
        self.ax_resid.grid(True, linestyle="--", alpha=0.4)

        self.fig.subplots_adjust(left=0.11, right=0.97, top=0.92, bottom=0.10)
        self.canvas.draw_idle()


# =============================================================================
# MAIN APPLICATION
# =============================================================================

class FastKineticsApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)

        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        init_w = min(1440, max(980, int(sw * 0.90)))
        init_h = min(840, max(620, int(sh * 0.84)))
        pos_x = max(0, (sw - init_w) // 2)
        pos_y = max(0, (sh - init_h) // 3)
        self.root.geometry(f"{init_w}x{init_h}+{pos_x}+{pos_y}")
        self.root.minsize(min(960, int(sw * 0.80)), min(580, int(sh * 0.72)))

        self.root.report_callback_exception = self._handle_tk_exception

        self.items = []
        self.last_browse_dir = os.getcwd()
        self.selected_item_indices = []
        self.active_item_idx = None
        self.selected_cycle_idx = None
        self._suppress_point_select_event = False
        self._pending_select_job = None
        self.fit_studio_win = None
        self.last_fit_kwargs = {}

        self.var_dt = tk.StringVar(value="15.0")
        self.var_center_wl = tk.StringVar(value="485.0")
        self.var_half_width = tk.StringVar(value="10.0")
        self.var_filter_mode = tk.StringVar(value=FILTER_MODE_OPTIONS[0])
        self.var_prefix = tk.StringVar(value="Em")
        self.var_sep = tk.StringVar(value=",")
        self.var_decimal_comma = tk.BooleanVar(value=False)
        self.var_sort_columns = tk.BooleanVar(value=True)
        self.var_show_import_preview = tk.BooleanVar(value=True)
        self.var_mad_thresh = tk.StringVar(value="3.5")

        self.var_show_numbers = tk.BooleanVar(value=False)
        self.var_show_fits_overlay = tk.BooleanVar(value=True)
        self.var_show_all_spectra = tk.BooleanVar(value=True)
        self.var_fit_series = tk.StringVar(value=SERIES_OPTIONS[0])
        self.var_fit_model = tk.StringVar(value="None")

        self.var_save_parent = tk.StringVar(value="")
        self.var_subfolder = tk.StringVar(value="Evaluated_Excel")
        self.var_status = tk.StringVar(
            value=f"{APP_TITLE} — Ready. Click any circular 'i' icon in a panel title for built-in manual help."
        )

        self._build_ui()

    def _handle_tk_exception(self, exc_type, exc_value, exc_tb):
        err_text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        self.var_status.set(f"Error: {exc_value}")
        messagebox.showerror("Runtime Error", f"{exc_value}\n\n{err_text[-800:]}")

    def _build_ui(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
            style.configure(
                "Primary.TButton", background="#1F4E78", foreground="white",
                borderwidth=0, focusthickness=0, padding=(12, 5),
                font=("Helvetica", 11, "bold") if sys.platform == "darwin" else ("Segoe UI", 9, "bold"),
            )
            style.map("Primary.TButton",
                background=[("disabled", "#9FB3C8"), ("pressed", "#163A5A"), ("active", "#2F5597")],
                foreground=[("disabled", "#E6ECF2")],
            )
            style.configure(
                "SmallPrimary.TButton", background="#1F4E78", foreground="white",
                borderwidth=0, focusthickness=0, padding=(6, 2),
                font=("Helvetica", 10, "bold") if sys.platform == "darwin" else ("Segoe UI", 8, "bold"),
            )
            style.map("SmallPrimary.TButton",
                background=[("disabled", "#9FB3C8"), ("pressed", "#163A5A"), ("active", "#2F5597")],
                foreground=[("disabled", "#E6ECF2")],
            )
            style.configure(
                "Secondary.TButton", background="#2F5597", foreground="white",
                borderwidth=0, focusthickness=0, padding=(9, 4),
                font=("Helvetica", 11, "bold") if sys.platform == "darwin" else ("Segoe UI", 9, "bold"),
            )
            style.map("Secondary.TButton",
                background=[("disabled", "#A6B8D4"), ("pressed", "#1F3B6E"), ("active", "#3D66AD")],
                foreground=[("disabled", "#E9EEF5")],
            )
            style.configure(
                "SmallSecondary.TButton", background="#2F5597", foreground="white",
                borderwidth=0, focusthickness=0, padding=(5, 1),
                font=("Helvetica", 9, "bold") if sys.platform == "darwin" else ("Segoe UI", 7, "bold"),
            )
            style.map("SmallSecondary.TButton",
                background=[("disabled", "#A6B8D4"), ("pressed", "#1F3B6E"), ("active", "#3D66AD")],
                foreground=[("disabled", "#E9EEF5")],
            )
            style.configure(
                "Accent.TButton", background="#C55A11", foreground="white",
                borderwidth=0, focusthickness=0, padding=(10, 5),
                font=("Helvetica", 11, "bold") if sys.platform == "darwin" else ("Segoe UI", 9, "bold"),
            )
            style.map("Accent.TButton",
                background=[("disabled", "#E0B495"), ("pressed", "#9A440B"), ("active", "#D96B1F")],
                foreground=[("disabled", "#F8F1EC")],
            )
            style.configure(
                "Success.TButton", background="#217346", foreground="white",
                borderwidth=0, focusthickness=0, padding=(14, 6),
                font=("Helvetica", 11, "bold") if sys.platform == "darwin" else ("Segoe UI", 10, "bold"),
            )
            style.map("Success.TButton",
                background=[("disabled", "#9FC5AE"), ("pressed", "#185735"), ("active", "#2A8F58")],
                foreground=[("disabled", "#EAF4EE")],
            )
        except tk.TclError:
            pass

        main_frame = ttk.Frame(self.root, padding=(8, 6, 8, 6))
        main_frame.pack(fill=tk.BOTH, expand=True)

        status_bar = ttk.Label(
            main_frame, textvariable=self.var_status, relief=tk.SUNKEN, anchor="w", padding=(6, 2)
        )
        status_bar.pack(fill=tk.X, side=tk.BOTTOM, pady=(4, 0))

        # PANEL 5 (Export Destination & Excel Generation)
        p5 = create_info_labelframe(
            main_frame, "5. Export Destination & Excel Generation", "panel5", padding=(8, 5)
        )
        p5.pack(fill=tk.X, side=tk.BOTTOM, pady=(4, 0))

        ttk.Button(
            p5, text="Choose Save Folder...", command=self.on_choose_save_folder
        ).grid(row=0, column=0, padx=(0, 6), sticky="w")

        e_save_parent = ttk.Entry(p5, textvariable=self.var_save_parent, width=42)
        e_save_parent.grid(row=0, column=1, padx=(0, 12), sticky="we")

        ttk.Label(p5, text="Subfolder Name:").grid(row=0, column=2, padx=(0, 4), sticky="w")
        e_sub = ttk.Entry(p5, textvariable=self.var_subfolder, width=18)
        e_sub.grid(row=0, column=3, padx=(0, 12), sticky="w")

        btn_export = ttk.Button(p5, text="  📊  EVALUATE & EXPORT ALL TO EXCEL  ", command=self.on_export_all, cursor="hand2", style="Success.TButton")
        btn_export.grid(row=0, column=4, padx=(4, 0), sticky="e")

        p5.columnconfigure(1, weight=1)

        # PANEL 1 (Top parameters)
        p1 = create_info_labelframe(
            main_frame,
            "1. Evaluation & Column Parsing Parameters",
            "panel1",
            padding=(8, 5),
        )
        p1.pack(fill=tk.X, side=tk.TOP, pady=(0, 5))

        ttk.Label(p1, text="Time Step (min):").grid(row=0, column=0, padx=(0, 4), sticky="w")
        e_dt = ttk.Entry(p1, textvariable=self.var_dt, width=7)
        e_dt.grid(row=0, column=1, padx=(0, 12))

        ttk.Label(p1, text="Center Wavelength (nm):").grid(row=0, column=2, padx=(0, 4), sticky="w")
        e_cwl = ttk.Entry(p1, textvariable=self.var_center_wl, width=7)
        e_cwl.grid(row=0, column=3, padx=(0, 12))

        ttk.Label(p1, text="Half-Width (+/- nm):").grid(row=0, column=4, padx=(0, 4), sticky="w")
        e_hw = ttk.Entry(p1, textvariable=self.var_half_width, width=6)
        e_hw.grid(row=0, column=5, padx=(0, 12))

        ttk.Label(p1, text="Column Filter:").grid(row=0, column=6, padx=(0, 4), sticky="w")
        cb_fmode = ttk.Combobox(
            p1, textvariable=self.var_filter_mode, values=FILTER_MODE_OPTIONS, state="readonly", width=21
        )
        cb_fmode.grid(row=0, column=7, padx=(0, 6))
        cb_fmode.bind("<<ComboboxSelected>>", lambda _e: self._on_main_filter_mode_changed())

        self.e_pref = ttk.Entry(p1, textvariable=self.var_prefix, width=10)
        self.e_pref.grid(row=0, column=8, padx=(0, 10))

        chk_prev = ttk.Checkbutton(
            p1, text="Preview on Add", variable=self.var_show_import_preview
        )
        chk_prev.grid(row=0, column=9, padx=(0, 10))

        ttk.Button(
            p1, text="Re-parse Loaded Files", command=self.on_apply_parameters
        ).grid(row=0, column=10, padx=(2, 8))

        btn_sw_overview = ttk.Button(p1, text="📘 Software Overview", command=lambda: ManualInfoDialog(self.root, "overview"), cursor="hand2", style="Primary.TButton")
        btn_sw_overview.grid(row=0, column=11, padx=(4, 0), sticky="e")
        p1.columnconfigure(11, weight=1)

        for widget in (e_dt, e_cwl, e_hw):
            widget.bind("<Return>", lambda _e: self.on_parameter_changed())
            widget.bind("<FocusOut>", lambda _e: self.on_parameter_changed())

        # MIDDLE WORKSPACE
        mid_pane = ttk.PanedWindow(main_frame, orient=tk.HORIZONTAL)
        mid_pane.pack(fill=tk.BOTH, expand=True)

        # PANEL 2
        p2 = create_info_labelframe(
            mid_pane, "2. Input Files (Multi-Select for Overlay)", "panel2", padding=6
        )
        mid_pane.add(p2, weight=24)

        btn_bar_p2 = ttk.Frame(p2)
        btn_bar_p2.pack(fill=tk.X, pady=(0, 4))

        ttk.Button(btn_bar_p2, text="+ Add Files...", command=self.on_add_files).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(btn_bar_p2, text="Preview / Re-import...", command=self.on_preview_active_file).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(btn_bar_p2, text="Remove", command=self.on_remove_file).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(btn_bar_p2, text="Clear", command=self.on_clear_files).pack(side=tk.LEFT)

        sel_bar_p2 = ttk.Frame(p2)
        sel_bar_p2.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(sel_bar_p2, text="Select All (Plot All)", command=self.on_select_all_files).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(sel_bar_p2, text="Active Only", command=self.on_select_active_only).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(sel_bar_p2, text="↑", width=2, command=lambda: self.on_move_file(-1)).pack(side=tk.LEFT, padx=(0, 2))
        ttk.Button(sel_bar_p2, text="↓", width=2, command=lambda: self.on_move_file(1)).pack(side=tk.LEFT)

        self.lbl_file_count = ttk.Label(sel_bar_p2, text="0 file(s)", foreground="#595959")
        self.lbl_file_count.pack(side=tk.RIGHT)

        ttk.Label(
            p2,
            text="Tip: Ctrl+Click or Shift+Click multiple files to overlay curves on the right plot.",
            foreground="#595959",
            font=("Segoe UI", 8)
        ).pack(anchor="w", side=tk.BOTTOM, pady=(4, 0))

        tree_f_frame = ttk.Frame(p2)
        tree_f_frame.pack(fill=tk.BOTH, expand=True)

        self.tree_files = ttk.Treeview(
            tree_f_frame,
            columns=("sample", "folder", "cycles", "dropped", "fit_r2"),
            show="headings",
            selectmode="extended"
        )
        self.tree_files.heading("sample", text="Sample / File")
        self.tree_files.heading("folder", text="Folder")
        self.tree_files.heading("cycles", text="Cycles")
        self.tree_files.heading("dropped", text="Drop")
        self.tree_files.heading("fit_r2", text="Fit R2")

        self.tree_files.column("sample", width=130, anchor="w")
        self.tree_files.column("folder", width=75, anchor="w")
        self.tree_files.column("cycles", width=48, anchor="center")
        self.tree_files.column("dropped", width=38, anchor="center")
        self.tree_files.column("fit_r2", width=52, anchor="center")

        sb_f = ttk.Scrollbar(tree_f_frame, orient=tk.VERTICAL, command=self.tree_files.yview)
        self.tree_files.configure(yscrollcommand=sb_f.set)
        self.tree_files.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_f.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree_files.bind("<<TreeviewSelect>>", self.on_file_selected)

        # PANEL 3
        p3 = create_info_labelframe(
            mid_pane, "3. Cycle Points & Spectrum Selector", "panel3", padding=6
        )
        mid_pane.add(p3, weight=27)

        btn_bar_p3 = ttk.Frame(p3)
        btn_bar_p3.pack(fill=tk.X, pady=(0, 4))

        ttk.Button(
            btn_bar_p3, text="Drop / Restore Selected", command=self.on_toggle_selected_points
        ).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(
            btn_bar_p3, text="Restore All", command=self.on_restore_all_points
        ).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(
            btn_bar_p3, text="Clear Sel.", command=self.on_clear_cycle_selection
        ).pack(side=tk.LEFT)

        mad_bar_p3 = ttk.Frame(p3)
        mad_bar_p3.pack(fill=tk.X, pady=(0, 4))

        ttk.Label(mad_bar_p3, text="MAD × σ:", font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT, padx=(0, 3))
        e_mad = ttk.Entry(mad_bar_p3, textvariable=self.var_mad_thresh, width=5)
        e_mad.pack(side=tk.LEFT, padx=(0, 5))

        btn_mad_cur = ttk.Button(mad_bar_p3, text="Auto-Filter (Current)", command=self.on_auto_filter_current, cursor="hand2", style="SmallSecondary.TButton")
        btn_mad_cur.pack(side=tk.LEFT, padx=(0, 4))

        btn_mad_all = ttk.Button(mad_bar_p3, text="Auto-Filter All", command=self.on_auto_filter_all, cursor="hand2", style="SmallPrimary.TButton")
        btn_mad_all.pack(side=tk.LEFT)

        self.lbl_active_spec_info = ttk.Label(
            p3,
            text="Highlighted spectrum: None (showing full series)",
            foreground="#C55A11",
            font=("Segoe UI", 8, "bold")
        )
        self.lbl_active_spec_info.pack(anchor="w", pady=(0, 3))

        ttk.Label(
            p3,
            text="Tip: Click any row to highlight its spectrum & kinetic point; double-click to drop/restore.",
            foreground="#595959",
            font=("Segoe UI", 8)
        ).pack(anchor="w", side=tk.BOTTOM, pady=(4, 0))

        tree_p_frame = ttk.Frame(p3)
        tree_p_frame.pack(fill=tk.BOTH, expand=True)

        self.tree_points = ttk.Treeview(
            tree_p_frame,
            columns=("idx", "label", "time", "intensity", "lmax", "status"),
            show="headings",
            selectmode="extended"
        )
        self.tree_points.heading("idx", text="#")
        self.tree_points.heading("label", text="Cycle")
        self.tree_points.heading("time", text="Time (min)")
        self.tree_points.heading("intensity", text="Raw Mean")
        self.tree_points.heading("lmax", text="Lambda_max")
        self.tree_points.heading("status", text="Status")

        self.tree_points.column("idx", width=34, anchor="center")
        self.tree_points.column("label", width=60, anchor="center")
        self.tree_points.column("time", width=66, anchor="e")
        self.tree_points.column("intensity", width=78, anchor="e")
        self.tree_points.column("lmax", width=76, anchor="e")
        self.tree_points.column("status", width=76, anchor="center")

        self.tree_points.tag_configure("dropped", background="#FFC7CE", foreground="#9C0006")
        self.tree_points.tag_configure("peak_shift", background="#FFEB9C", foreground="#9C6500")
        self.tree_points.tag_configure("normal", background="#FFFFFF", foreground="#000000")

        sb_p = ttk.Scrollbar(tree_p_frame, orient=tk.VERTICAL, command=self.tree_points.yview)
        self.tree_points.configure(yscrollcommand=sb_p.set)
        self.tree_points.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_p.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree_points.bind("<<TreeviewSelect>>", self.on_point_row_selected)
        self.tree_points.bind("<Double-1>", lambda _e: self.on_toggle_selected_points())

        # PANEL 4
        p4 = create_info_labelframe(
            mid_pane, "4. Full Spectrum (Top) & Kinetic Curve Preview (Bottom)", "panel4", padding=6
        )
        mid_pane.add(p4, weight=49)

        ctrl_row = ttk.Frame(p4)
        ctrl_row.pack(fill=tk.X, pady=(0, 4))

        ttk.Label(ctrl_row, text="Series:").pack(side=tk.LEFT, padx=(0, 3))
        cb_series = ttk.Combobox(
            ctrl_row, textvariable=self.var_fit_series, values=SERIES_OPTIONS, state="readonly", width=15
        )
        cb_series.pack(side=tk.LEFT, padx=(0, 5))
        cb_series.bind("<<ComboboxSelected>>", lambda _e: self.refresh_current_file_view(rebuild_table=False))

        chk_num = ttk.Checkbutton(
            ctrl_row,
            text="#",
            variable=self.var_show_numbers,
            command=lambda: self.refresh_current_file_view(rebuild_table=False)
        )
        chk_num.pack(side=tk.LEFT, padx=(0, 3))

        chk_fits = ttk.Checkbutton(
            ctrl_row,
            text="Fits",
            variable=self.var_show_fits_overlay,
            command=lambda: self.refresh_current_file_view(rebuild_table=False)
        )
        chk_fits.pack(side=tk.LEFT, padx=(0, 3))

        chk_all_spec = ttk.Checkbutton(
            ctrl_row,
            text="All Spectra",
            variable=self.var_show_all_spectra,
            command=self.on_toggle_all_spectra_mode
        )
        chk_all_spec.pack(side=tk.LEFT, padx=(0, 4))

        btn_open_fit = ttk.Button(ctrl_row, text="📈 Fit Studio...", command=self.on_open_fitting_studio, cursor="hand2", style="Accent.TButton")
        btn_open_fit.pack(side=tk.RIGHT, padx=(3, 0))

        btn_export_plot = ttk.Button(ctrl_row, text="💾 Export (.py/.tex)", command=self.export_plot_code_dialog, cursor="hand2", style="Secondary.TButton")
        btn_export_plot.pack(side=tk.RIGHT)

        toolbar_frame = ttk.Frame(p4)
        toolbar_frame.pack(fill=tk.X, side=tk.BOTTOM)

        self.fig = Figure(figsize=(6.2, 4.8), dpi=100)
        gs_p4 = GridSpec(2, 1, height_ratios=[1.0, 1.15], hspace=0.40, figure=self.fig)
        self.ax_spec = self.fig.add_subplot(gs_p4[0])
        self.ax = self.fig.add_subplot(gs_p4[1])
        self.fig.subplots_adjust(left=0.13, right=0.97, top=0.93, bottom=0.09)

        self._init_empty_plots()

        self.canvas = FigureCanvasTkAgg(self.fig, master=p4)
        self.canvas.draw()
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

        self.canvas.mpl_connect("pick_event", self.on_plot_point_picked)

        self.toolbar = NavigationToolbar2Tk(self.canvas, toolbar_frame)
        self.toolbar.update()

    def _on_main_filter_mode_changed(self):
        needs_text = self.var_filter_mode.get() in ("Starts with prefix", "Contains text")
        self.e_pref.configure(state=tk.NORMAL if needs_text else tk.DISABLED)

    def _get_filter_description(self):
        mode = self.var_filter_mode.get()
        txt = self.var_prefix.get().strip()
        if mode == "Starts with prefix":
            return f"Starts with '{txt}'"
        elif mode == "Contains text":
            return f"Contains '{txt}'"
        elif mode == "Numeric / Numbered only":
            return "Numeric / Numbered only"
        return "All numeric columns"

    def _init_empty_plots(self):
        self.ax_spec.clear()
        self.ax_spec.set_title("Emission Spectra (select a file to view full spectrum series)", fontsize=9.5, color="#1F4E78")
        self.ax_spec.set_xlabel("Wavelength (nm)", fontsize=8.5)
        self.ax_spec.set_ylabel("Intensity (counts)", fontsize=8.5)
        self.ax_spec.tick_params(labelsize=8)
        self.ax_spec.grid(True, linestyle="--", alpha=0.4)

        self.ax.clear()
        self.ax.set_title("Kinetic Curve Preview", fontsize=9.5, color="#1F4E78")
        self.ax.set_xlabel("Time (min)", fontsize=8.5)
        self.ax.set_ylabel("Normalised Fluorescence (a.u.)", fontsize=8.5)
        self.ax.tick_params(labelsize=8)
        self.ax.grid(True, linestyle="--", alpha=0.4)
        self.fig.subplots_adjust(left=0.13, right=0.97, top=0.93, bottom=0.09)

    # -------------------------------------------------------------------------
    # ROBUST soft_l1 + MAD OUTLIER FILTERING ACTIONS
    # -------------------------------------------------------------------------
    def _get_mad_threshold(self):
        try:
            val = float(self.var_mad_thresh.get().strip().replace(",", "."))
        except ValueError:
            raise ValueError("MAD multiplier threshold must be a valid number (e.g. 3.5).")
        if val <= 0:
            raise ValueError("MAD multiplier threshold must be greater than 0.")
        return val

    def _run_mad_filter_on_item(self, item_idx, dt_min, center_wl, half_width, mad_thresh):
        it = self.items[item_idx]
        wl = it['wavelengths']
        intens = it['intensities']
        n_cyc = it['n_cycles']

        mask = (wl >= center_wl - half_width) & (wl <= center_wl + half_width)
        if not np.any(mask):
            raise ValueError(f"Target wavelength window outside spectrum in '{it['filename']}'.")

        raw_mean = np.mean(intens[mask, :], axis=0)
        times = np.arange(n_cyc, dtype=float) * dt_min

        chosen_model = self.var_fit_model.get()
        if chosen_model == "None" and it.get('fit_result') is not None:
            chosen_model = it['fit_result']['model_name']

        res = filter_outliers_robust_mad(
            t=times,
            y=raw_mean,
            model_name=chosen_model,
            mad_threshold=mad_thresh,
            rel_amp_floor=0.03,
        )
        it['dropped_set'] = set(int(idx) for idx in res['outlier_indices'])

        if it.get('fit_result') is not None or it.get('fit_error') is not None:
            prev_model = self.var_fit_model.get()
            if it.get('fit_result') is not None:
                self.var_fit_model.set(it['fit_result']['model_name'])
            self._fit_single_item(item_idx)
            self.var_fit_model.set(prev_model)

        return res

    def on_auto_filter_current(self):
        if self.active_item_idx is None:
            messagebox.showwarning("No File Selected", "Please select a measurement file first.")
            return
        try:
            dt_min, center_wl, half_width = self.get_numeric_params()
            mad_thresh = self._get_mad_threshold()
            res = self._run_mad_filter_on_item(
                self.active_item_idx, dt_min, center_wl, half_width, mad_thresh
            )
        except Exception as exc:
            messagebox.showerror("MAD Filter Error", str(exc))
            return

        it = self.items[self.active_item_idx]
        self._update_all_file_row_counts()
        self.refresh_current_file_view(rebuild_table=True)
        if self.fit_studio_win is not None and self.fit_studio_win.winfo_exists():
            self.fit_studio_win.redraw_fit_plots()

        self.var_status.set(
            f"Auto-Filter ({res['model_used']}, {mad_thresh:.1f}×MAD): '{it['filename']}' -> "
            f"{res['n_removed']} outlier(s) dropped ({res['pct_removed']:.1f}%)."
        )

    def on_auto_filter_all(self):
        if not self.items:
            messagebox.showwarning("No Files Loaded", "Please add measurement files first.")
            return
        try:
            dt_min, center_wl, half_width = self.get_numeric_params()
            mad_thresh = self._get_mad_threshold()
        except ValueError as exc:
            messagebox.showerror("Invalid Parameters", str(exc))
            return

        summary_lines = []
        total_dropped = 0
        used_model_name = "4-Param Power-Law Logistic"

        for idx in range(len(self.items)):
            try:
                res = self._run_mad_filter_on_item(
                    idx, dt_min, center_wl, half_width, mad_thresh
                )
                used_model_name = res['model_used']
                total_dropped += res['n_removed']
                summary_lines.append(
                    f"• {self.items[idx]['filename']}: {res['n_removed']} dropped ({res['pct_removed']:.1f}%)"
                )
            except Exception as exc:
                summary_lines.append(f"• {self.items[idx]['filename']}: Error ({exc})")

        self._update_all_file_row_counts()
        self.refresh_current_file_view(rebuild_table=True)
        if self.fit_studio_win is not None and self.fit_studio_win.winfo_exists():
            self.fit_studio_win.redraw_fit_plots()

        self.var_status.set(
            f"Batch MAD filter ({mad_thresh:.1f}×σ, {used_model_name}): {total_dropped} outlier(s) dropped across {len(self.items)} file(s)."
        )
        messagebox.showinfo(
            "Batch MAD Outlier Filtering Complete",
            f"Pre-fit model: {used_model_name} (loss='soft_l1')\n"
            f"Threshold: {mad_thresh:.1f} × σ_MAD (with 3.0% amplitude floor)\n\n"
            + "\n".join(summary_lines)
        )

    # -------------------------------------------------------------------------
    # EDITABLE PYTHON / LATEX PLOT EXPORT DIALOG
    # -------------------------------------------------------------------------
    def export_plot_code_dialog(self, override_indices=None, parent_win=None):
        parent = parent_win or self.root
        target_indices = override_indices if override_indices is not None else self.selected_item_indices

        if not self.items or not target_indices:
            messagebox.showwarning("No Curves Selected", "Select at least one file/curve to export.", parent=parent)
            return

        try:
            dt_min, center_wl, half_width = self.get_numeric_params()
        except ValueError as e:
            messagebox.showerror("Invalid Parameters", str(e), parent=parent)
            return

        bundle = collect_plot_export_bundle(
            items=self.items,
            selected_indices=target_indices,
            dt_min=dt_min,
            center_wl=center_wl,
            half_width=half_width,
            series_type=self.var_fit_series.get(),
            show_fits=self.var_show_fits_overlay.get(),
            show_numbers=self.var_show_numbers.get(),
        )
        if not bundle["curves"]:
            messagebox.showwarning("Empty Plot", "No valid data points in the selected wavelength window.", parent=parent)
            return

        default_dir = self.var_save_parent.get().strip() or self.last_browse_dir
        default_name = (
            f"{bundle['curves'][0]['name']}_plot"
            if len(bundle["curves"]) == 1
            else f"Fast_kinetics_comparison_{len(bundle['curves'])}curves"
        )

        file_path = filedialog.asksaveasfilename(
            parent=parent,
            title="Export Editable Figure Source (.py, .tex, or Both)",
            initialdir=default_dir,
            initialfile=default_name,
            defaultextension=".py",
            filetypes=[
                ("Both Editable Python (.py) & LaTeX/PGFPlots (.tex)", "*.py"),
                ("Editable Python Matplotlib Script (*.py)", "*.py"),
                ("Editable LaTeX / PGFPlots Figure (*.tex)", "*.tex"),
            ]
        )
        if not file_path:
            return

        base_no_ext, ext = os.path.splitext(file_path)
        ext_lower = ext.lower()

        saved_files = []
        try:
            if ext_lower == ".tex":
                generate_editable_latex_pgfplots(bundle, file_path)
                saved_files.append(file_path)
            else:
                py_path = base_no_ext + ".py"
                tex_path = base_no_ext + ".tex"
                generate_editable_python_script(bundle, py_path)
                generate_editable_latex_pgfplots(bundle, tex_path)
                saved_files.extend([py_path, tex_path])
        except Exception as exc:
            messagebox.showerror("Export Error", f"Failed to write editable plot file:\n{exc}", parent=parent)
            return

        self.var_status.set(f"Exported editable figure source: {', '.join(os.path.basename(p) for p in saved_files)}")
        messagebox.showinfo(
            "Editable Figure Exported",
            "Generated standalone editable figure file(s):\n\n"
            + "\n".join(f"• {p}" for p in saved_files),
            parent=parent
        )

    # -------------------------------------------------------------------------
    # PARAMETER & POPUP HELPERS
    # -------------------------------------------------------------------------
    def get_numeric_params(self):
        try:
            dt_min = float(self.var_dt.get().strip().replace(",", "."))
            center_wl = float(self.var_center_wl.get().strip().replace(",", "."))
            half_width = float(self.var_half_width.get().strip().replace(",", "."))
        except ValueError:
            raise ValueError("Time Step, Center Wavelength, and Half-Width must be valid numbers.")

        if dt_min <= 0:
            raise ValueError("Time Step (min) must be greater than 0.")
        if half_width < 0:
            raise ValueError("Window Half-Width cannot be negative.")

        return dt_min, center_wl, half_width

    def on_parameter_changed(self):
        for it in self.items:
            it['fit_result'] = None
            it['fit_error'] = None
        self.refresh_file_list(select_indices=self.selected_item_indices)
        if self.fit_studio_win is not None and self.fit_studio_win.winfo_exists():
            self.fit_studio_win.redraw_fit_plots()

    def on_open_fitting_studio(self):
        if not self.items:
            messagebox.showwarning("No Files Loaded", "Please add at least one measurement file first.")
            return
        if self.fit_studio_win is not None and self.fit_studio_win.winfo_exists():
            self.fit_studio_win.lift()
            self.fit_studio_win._sync_sample_list()
            self.fit_studio_win.redraw_fit_plots()
        else:
            self.fit_studio_win = CurveFittingWindow(self)

    def _fit_single_item(self, item_idx, fit_kwargs=None):
        dt_min, center_wl, half_width = self.get_numeric_params()
        model_name = self.var_fit_model.get()
        series_type = self.var_fit_series.get()
        kw = fit_kwargs if fit_kwargs is not None else self.last_fit_kwargs

        it = self.items[item_idx]
        if model_name == "None":
            it['fit_result'] = None
            it['fit_error'] = None
            return

        wl = it['wavelengths']
        intens = it['intensities']
        n_cyc = it['n_cycles']
        dropped = it['dropped_set']
        keep_idx = [i for i in range(n_cyc) if i not in dropped]
        if len(keep_idx) < 4:
            it['fit_result'] = None
            it['fit_error'] = "Too few kept points"
            return

        wl_min_target = center_wl - half_width
        wl_max_target = center_wl + half_width
        mask = (wl >= wl_min_target) & (wl <= wl_max_target)
        if not np.any(mask):
            it['fit_result'] = None
            it['fit_error'] = "Wavelength out of range"
            return

        raw_kept = np.mean(intens[mask, :][:, keep_idx], axis=0)
        t_kept = np.array(keep_idx, dtype=float) * dt_min
        y_kept, _, _ = compute_series_values(raw_kept, series_type)

        try:
            res = fit_curve_data(model_name, t_kept, y_kept, **kw)
            res["series_type"] = series_type
            res["t_kept"] = t_kept
            it['fit_result'] = res
            it['fit_error'] = None
        except Exception as exc:
            it['fit_result'] = None
            it['fit_error'] = str(exc)

    # -------------------------------------------------------------------------
    # PANEL 2 ACTIONS & MULTI-SELECT
    # -------------------------------------------------------------------------
    def on_add_files(self):
        paths = filedialog.askopenfilenames(
            title="Add Raw Fluorimeter .txt/.csv Files (From Any Folder)",
            initialdir=self.last_browse_dir,
            filetypes=[("Text/CSV Files", "*.txt *.csv"), ("All Files", "*.*")]
        )
        if not paths:
            return

        self.last_browse_dir = os.path.dirname(paths[0])
        existing_paths = {it['filepath'] for it in self.items}
        new_paths = [os.path.normpath(p) for p in paths if os.path.normpath(p) not in existing_paths]
        if not new_paths:
            self.var_status.set("Selected file(s) are already in the list.")
            return

        if self.var_show_import_preview.get():
            dlg = FileImportPreviewDialog(
                self.root,
                new_paths,
                init_sep=self.var_sep.get(),
                init_decimal_comma=self.var_decimal_comma.get(),
                init_filter_mode=self.var_filter_mode.get(),
                init_filter_text=self.var_prefix.get().strip(),
                init_sort_columns=self.var_sort_columns.get(),
            )
            self.root.wait_window(dlg)
            if dlg.result is None:
                self.var_status.set("File import cancelled.")
                return
            self.var_sep.set(dlg.result["sep"])
            self.var_decimal_comma.set(dlg.result["decimal_comma"])
            self.var_filter_mode.set(dlg.result["filter_mode"])
            self.var_prefix.set(dlg.result["filter_text"])
            self.var_sort_columns.set(dlg.result["sort_columns"])
            self._on_main_filter_mode_changed()

        sep = self.var_sep.get()
        dec_comma = self.var_decimal_comma.get()
        f_mode = self.var_filter_mode.get()
        f_text = self.var_prefix.get().strip()
        do_sort = self.var_sort_columns.get()

        added = 0
        errors = []
        for norm_p in new_paths:
            try:
                parsed = parse_fluorimeter_txt(
                    norm_p,
                    required_prefix=f_text,
                    filter_mode=f_mode,
                    sep=sep,
                    decimal_comma=dec_comma,
                    sort_columns=do_sort,
                )
                self.items.append(parsed)
                added += 1
            except Exception as exc:
                errors.append(f"{os.path.basename(norm_p)}: {exc}")

        if self.items and not self.var_save_parent.get().strip():
            self.var_save_parent.set(os.path.dirname(self.items[0]['filepath']))

        new_sel = [len(self.items) - 1] if added > 0 else self.selected_item_indices
        self.refresh_file_list(select_indices=new_sel)
        if self.fit_studio_win is not None and self.fit_studio_win.winfo_exists():
            self.fit_studio_win._sync_sample_list()
            self.fit_studio_win.redraw_fit_plots()

        self.var_status.set(f"Added {added} file(s). Total in queue: {len(self.items)}.")

        if errors:
            messagebox.showwarning(
                "Some Files Skipped",
                "The following file(s) could not be loaded:\n\n" + "\n".join(errors)
            )

    def on_preview_active_file(self):
        if not self.items:
            messagebox.showinfo("No Files", "Add at least one file first to preview or change separator/filter.")
            return
        idx = self.active_item_idx if self.active_item_idx is not None else 0
        it = self.items[idx]
        opts = it.get("parse_opts", {})

        dlg = FileImportPreviewDialog(
            self.root,
            [it["filepath"]],
            init_sep=opts.get("sep", self.var_sep.get()),
            init_decimal_comma=opts.get("decimal_comma", self.var_decimal_comma.get()),
            init_filter_mode=opts.get("filter_mode", self.var_filter_mode.get()),
            init_filter_text=opts.get("filter_text", self.var_prefix.get().strip()),
            init_sort_columns=opts.get("sort_columns", self.var_sort_columns.get()),
        )
        self.root.wait_window(dlg)
        if dlg.result is None:
            return

        self.var_sep.set(dlg.result["sep"])
        self.var_decimal_comma.set(dlg.result["decimal_comma"])
        self.var_filter_mode.set(dlg.result["filter_mode"])
        self.var_prefix.set(dlg.result["filter_text"])
        self.var_sort_columns.set(dlg.result["sort_columns"])
        self._on_main_filter_mode_changed()

        try:
            new_it = parse_fluorimeter_txt(
                it["filepath"],
                required_prefix=dlg.result["filter_text"],
                filter_mode=dlg.result["filter_mode"],
                sep=dlg.result["sep"],
                decimal_comma=dlg.result["decimal_comma"],
                sort_columns=dlg.result["sort_columns"],
            )
            new_it["dropped_set"] = {d for d in it["dropped_set"] if d < new_it["n_cycles"]}
            self.items[idx] = new_it
            self.refresh_file_list(select_indices=self.selected_item_indices)
            self.var_status.set(f"Re-imported '{new_it['filename']}' ({new_it['n_cycles']} columns).")
        except Exception as exc:
            messagebox.showerror("Re-import Error", str(exc))

    def on_select_all_files(self):
        if not self.items:
            return
        all_idx = list(range(len(self.items)))
        self.refresh_file_list(select_indices=all_idx)
        self.var_status.set(f"Selected all {len(self.items)} curve(s) for overlay plot.")

    def on_select_active_only(self):
        if not self.items:
            return
        idx = self.active_item_idx if self.active_item_idx is not None else 0
        idx = min(max(idx, 0), len(self.items) - 1)
        self.refresh_file_list(select_indices=[idx])
        self.var_status.set(f"Showing single curve: '{self.items[idx]['filename']}'.")

    def on_remove_file(self):
        if not self.selected_item_indices:
            return
        to_remove = sorted(set(self.selected_item_indices), reverse=True)
        for idx in to_remove:
            if 0 <= idx < len(self.items):
                del self.items[idx]
        next_sel = [min(to_remove[-1], len(self.items) - 1)] if self.items else []
        self.refresh_file_list(select_indices=next_sel)
        if self.fit_studio_win is not None and self.fit_studio_win.winfo_exists():
            self.fit_studio_win._sync_sample_list()
            self.fit_studio_win.redraw_fit_plots()
        self.var_status.set(f"Removed {len(to_remove)} file(s).")

    def on_clear_files(self):
        self.items.clear()
        self.selected_item_indices = []
        self.active_item_idx = None
        self.selected_cycle_idx = None
        self.refresh_file_list(select_indices=[])
        if self.fit_studio_win is not None and self.fit_studio_win.winfo_exists():
            self.fit_studio_win._sync_sample_list()
            self.fit_studio_win.redraw_fit_plots()
        self.var_status.set("Cleared all files.")

    def on_move_file(self, direction):
        idx = self.active_item_idx
        if idx is None or len(self.selected_item_indices) != 1:
            return
        new_idx = idx + direction
        if 0 <= new_idx < len(self.items):
            self.items[idx], self.items[new_idx] = self.items[new_idx], self.items[idx]
            self.refresh_file_list(select_indices=[new_idx])

    def refresh_file_list(self, select_indices=None):
        for row_id in self.tree_files.get_children():
            self.tree_files.delete(row_id)

        for idx, it in enumerate(self.items):
            kept_count = it['n_cycles'] - len(it['dropped_set'])
            fr = it.get('fit_result')
            r2_str = f"{fr['r2']:.3f}" if fr is not None else ("Err" if it.get('fit_error') else "-")
            self.tree_files.insert(
                "",
                tk.END,
                iid=str(idx),
                values=(
                    it['filename'],
                    it['folder_name'],
                    f"{kept_count}/{it['n_cycles']}",
                    len(it['dropped_set']),
                    r2_str
                )
            )

        self.lbl_file_count.config(text=f"{len(self.items)} file(s)")

        valid_sel = [i for i in (select_indices or []) if 0 <= i < len(self.items)]
        if valid_sel:
            self.tree_files.selection_set([str(i) for i in valid_sel])
            self.tree_files.focus(str(valid_sel[0]))
            self.selected_item_indices = valid_sel
            self.active_item_idx = valid_sel[0]
            self.selected_cycle_idx = None
            self.refresh_current_file_view(rebuild_table=True)
        else:
            self.selected_item_indices = []
            self.active_item_idx = None
            self.selected_cycle_idx = None
            self.clear_point_table_and_plot()

    def on_file_selected(self, _event=None):
        sel = self.tree_files.selection()
        if not sel:
            self.selected_item_indices = []
            self.active_item_idx = None
            self.selected_cycle_idx = None
            self.clear_point_table_and_plot()
            return

        self.selected_item_indices = [int(s) for s in sel]
        focus_id = self.tree_files.focus()
        if focus_id and int(focus_id) in self.selected_item_indices:
            new_active = int(focus_id)
        else:
            new_active = self.selected_item_indices[0]

        if new_active != self.active_item_idx:
            self.selected_cycle_idx = None
        self.active_item_idx = new_active

        self.refresh_current_file_view(rebuild_table=True)
        if self.fit_studio_win is not None and self.fit_studio_win.winfo_exists():
            self.fit_studio_win._sync_sample_list()
            self.fit_studio_win.redraw_fit_plots()

    def on_apply_parameters(self):
        if not self.items:
            return

        f_mode = self.var_filter_mode.get()
        f_text = self.var_prefix.get().strip()
        sep = self.var_sep.get()
        dec_comma = self.var_decimal_comma.get()
        do_sort = self.var_sort_columns.get()

        re_parsed = []
        errors = []
        for it in self.items:
            try:
                new_it = parse_fluorimeter_txt(
                    it['filepath'],
                    required_prefix=f_text,
                    filter_mode=f_mode,
                    sep=sep,
                    decimal_comma=dec_comma,
                    sort_columns=do_sort,
                )
                new_it['dropped_set'] = {
                    d for d in it['dropped_set'] if d < new_it['n_cycles']
                }
                re_parsed.append(new_it)
            except Exception as exc:
                errors.append(f"{it['filename']}: {exc}")
                re_parsed.append(it)

        self.items = re_parsed
        self.refresh_file_list(select_indices=self.selected_item_indices)
        self.var_status.set("Re-parsed files and updated active view.")
        if errors:
            messagebox.showwarning("Re-parse Warning", "\n".join(errors))

    # -------------------------------------------------------------------------
    # SPECTRUM / CYCLE SELECTION & PLOT CLICK SYNC (NON-REENTRANT / DEBOUNCED)
    # -------------------------------------------------------------------------
    def on_toggle_all_spectra_mode(self):
        if not self.var_show_all_spectra.get() and self.active_item_idx is not None:
            it = self.items[self.active_item_idx]
            if self.selected_cycle_idx is None or not (0 <= self.selected_cycle_idx < it['n_cycles']):
                keep_idx = [i for i in range(it['n_cycles']) if i not in it['dropped_set']]
                self.selected_cycle_idx = keep_idx[0] if keep_idx else (0 if it['n_cycles'] > 0 else None)
                if self.selected_cycle_idx is not None:
                    self._sync_tree_points_selection(self.selected_cycle_idx)
        self.refresh_current_file_view(rebuild_table=False)

    def on_clear_cycle_selection(self):
        self.selected_cycle_idx = None
        self.var_show_all_spectra.set(True)
        self._suppress_point_select_event = True
        try:
            self.tree_points.selection_remove(self.tree_points.selection())
        finally:
            self._suppress_point_select_event = False
        self.refresh_current_file_view(rebuild_table=False)
        self.var_status.set("Cleared cycle highlight — showing full spectrum series.")

    def _sync_tree_points_selection(self, pt_idx):
        iid = str(pt_idx)
        self._suppress_point_select_event = True
        try:
            if self.tree_points.exists(iid):
                self.tree_points.selection_set(iid)
                self.tree_points.focus(iid)
                self.tree_points.see(iid)
        finally:
            self._suppress_point_select_event = False

    def on_point_row_selected(self, _event=None):
        if self._suppress_point_select_event or self.active_item_idx is None:
            return
        if self._pending_select_job is not None:
            try:
                self.root.after_cancel(self._pending_select_job)
            except Exception:
                pass
        self._pending_select_job = self.root.after(25, self._apply_point_row_selection)

    def _apply_point_row_selection(self):
        self._pending_select_job = None
        if self.active_item_idx is None or not (0 <= self.active_item_idx < len(self.items)):
            return
        sel = self.tree_points.selection()
        if not sel:
            return

        focus_id = self.tree_points.focus()
        if focus_id and focus_id in sel:
            pt_idx = int(focus_id)
        else:
            pt_idx = int(sel[0])

        it = self.items[self.active_item_idx]
        if 0 <= pt_idx < it['n_cycles']:
            self.selected_cycle_idx = pt_idx
            self.refresh_current_file_view(rebuild_table=False)
            try:
                dt_min, _, _ = self.get_numeric_params()
                t_val = pt_idx * dt_min
                self.var_status.set(
                    f"Highlighted spectrum #{pt_idx + 1} ({it['labels'][pt_idx]}, t = {t_val:.1f} min, "
                    f"λ_max = {it['lmax_all'][pt_idx]:.1f} nm)."
                )
            except Exception:
                pass

    def on_plot_point_picked(self, event):
        if self.toolbar.mode != "":
            return
        if len(self.selected_item_indices) != 1 or self.active_item_idx is None:
            return
        if not hasattr(event, "ind") or len(event.ind) == 0:
            return

        pt_idx = int(event.ind[0])
        it = self.items[self.active_item_idx]
        if not (0 <= pt_idx < it['n_cycles']):
            return

        self.selected_cycle_idx = pt_idx

        if pt_idx in it['dropped_set']:
            it['dropped_set'].remove(pt_idx)
            action_txt = "Restored"
        else:
            it['dropped_set'].add(pt_idx)
            action_txt = "Dropped"

        if it['fit_result'] is not None or it['fit_error'] is not None:
            prev_model = self.var_fit_model.get()
            if it['fit_result'] is not None:
                self.var_fit_model.set(it['fit_result']['model_name'])
            self._fit_single_item(self.active_item_idx)
            self.var_fit_model.set(prev_model)

        self._update_all_file_row_counts()
        self.refresh_current_file_view(rebuild_table=True)
        if self.fit_studio_win is not None and self.fit_studio_win.winfo_exists():
            self.fit_studio_win.redraw_fit_plots()

        self._sync_tree_points_selection(pt_idx)
        self.var_status.set(f"{action_txt} & highlighted point #{pt_idx + 1} ({it['labels'][pt_idx]}) via plot click.")

    def on_toggle_selected_points(self):
        if self.active_item_idx is None:
            return
        sel = self.tree_points.selection()
        if not sel:
            return

        it = self.items[self.active_item_idx]
        for iid in sel:
            pt_idx = int(iid)
            if pt_idx in it['dropped_set']:
                it['dropped_set'].remove(pt_idx)
            else:
                it['dropped_set'].add(pt_idx)

        if it['fit_result'] is not None or it['fit_error'] is not None:
            prev_model = self.var_fit_model.get()
            if it['fit_result'] is not None:
                self.var_fit_model.set(it['fit_result']['model_name'])
            self._fit_single_item(self.active_item_idx)
            self.var_fit_model.set(prev_model)

        self._update_all_file_row_counts()
        self.refresh_current_file_view(rebuild_table=True)
        if self.fit_studio_win is not None and self.fit_studio_win.winfo_exists():
            self.fit_studio_win.redraw_fit_plots()

    def on_restore_all_points(self):
        if self.active_item_idx is None:
            return
        it = self.items[self.active_item_idx]
        it['dropped_set'].clear()

        if it['fit_result'] is not None or it['fit_error'] is not None:
            prev_model = self.var_fit_model.get()
            if it['fit_result'] is not None:
                self.var_fit_model.set(it['fit_result']['model_name'])
            self._fit_single_item(self.active_item_idx)
            self.var_fit_model.set(prev_model)

        self._update_all_file_row_counts()
        self.refresh_current_file_view(rebuild_table=True)
        if self.fit_studio_win is not None and self.fit_studio_win.winfo_exists():
            self.fit_studio_win.redraw_fit_plots()

    def _update_all_file_row_counts(self):
        for idx, it in enumerate(self.items):
            kept_count = it['n_cycles'] - len(it['dropped_set'])
            fr = it.get('fit_result')
            r2_str = f"{fr['r2']:.3f}" if fr is not None else ("Err" if it.get('fit_error') else "-")
            if self.tree_files.exists(str(idx)):
                self.tree_files.item(
                    str(idx),
                    values=(
                        it['filename'],
                        it['folder_name'],
                        f"{kept_count}/{it['n_cycles']}",
                        len(it['dropped_set']),
                        r2_str
                    )
                )

    def clear_point_table_and_plot(self):
        self._suppress_point_select_event = True
        try:
            for row_id in self.tree_points.get_children():
                self.tree_points.delete(row_id)
        finally:
            self._suppress_point_select_event = False
        self.lbl_active_spec_info.config(text="Highlighted spectrum: None")
        self._init_empty_plots()
        self.canvas.draw_idle()

    def _draw_top_spectra_panel(self, it_act, dt_min, wl_min_target, wl_max_target):
        self.ax_spec.clear()
        wl = it_act['wavelengths']
        intens = it_act['intensities']
        labels = it_act['labels']
        lmax_arr = it_act['lmax_all']
        n_cyc = it_act['n_cycles']
        dropped = it_act['dropped_set']

        self.ax_spec.axvspan(
            wl_min_target, wl_max_target,
            color="#E9EDF4", alpha=0.75, zorder=0,
            label=f"Eval. window ({wl_min_target:.0f}–{wl_max_target:.0f} nm)"
        )

        sel_cyc = self.selected_cycle_idx
        if sel_cyc is not None and not (0 <= sel_cyc < n_cyc):
            sel_cyc = None
            self.selected_cycle_idx = None

        show_all = self.var_show_all_spectra.get()

        effective_sel = sel_cyc
        if not show_all and effective_sel is None and n_cyc > 0:
            keep_idx = [i for i in range(n_cyc) if i not in dropped]
            effective_sel = keep_idx[0] if keep_idx else 0

        if effective_sel is not None:
            if show_all and n_cyc > 1:
                bg_kept_segs = [np.column_stack((wl, intens[:, i])) for i in range(n_cyc) if i != effective_sel and i not in dropped]
                bg_drop_segs = [np.column_stack((wl, intens[:, i])) for i in range(n_cyc) if i != effective_sel and i in dropped]
                if bg_kept_segs:
                    lc_kept = LineCollection(bg_kept_segs, colors="#B8B8B8", linewidths=0.75, alpha=0.45, zorder=1)
                    self.ax_spec.add_collection(lc_kept)
                if bg_drop_segs:
                    lc_drop = LineCollection(bg_drop_segs, colors="#D9A7A7", linewidths=0.75, linestyles="dashed", alpha=0.35, zorder=1)
                    self.ax_spec.add_collection(lc_drop)

            spec_y = intens[:, effective_sel]
            t_sel = effective_sel * dt_min
            lmax_sel = float(lmax_arr[effective_sel])
            ymax_sel = float(np.max(spec_y))
            drop_tag = " [DROPPED]" if effective_sel in dropped else ""

            self.ax_spec.plot(
                wl, spec_y,
                color="#C55A11",
                linewidth=2.3,
                zorder=4,
                label=f"#{effective_sel + 1} {labels[effective_sel]} ({t_sel:.1f} min){drop_tag}"
            )
            self.ax_spec.scatter(
                [lmax_sel], [ymax_sel],
                color="#1F4E78", s=45, zorder=5,
                label=f"λ_max = {lmax_sel:.1f} nm"
            )
            self.ax_spec.autoscale_view()

            mode_desc = "Full series greyed out" if show_all else "Single spectrum mode"
            self.ax_spec.set_title(
                f"{it_act['filename']} — Spectrum #{effective_sel + 1} ({labels[effective_sel]}, t = {t_sel:.1f} min) [{mode_desc}]",
                fontsize=9.5,
                fontweight="bold",
                color="#C55A11"
            )
            self.ax_spec.legend(loc="upper right", fontsize=7.5, framealpha=0.9)
        else:
            kept_list = [i for i in range(n_cyc) if i not in dropped]
            cmap = get_viridis_cmap()
            denom = max(len(kept_list) - 1, 1)

            if kept_list:
                segs = [np.column_stack((wl, intens[:, i])) for i in kept_list]
                cols = [cmap(0.10 + 0.82 * (rank / denom)) for rank in range(len(kept_list))]
                lc = LineCollection(segs, colors=cols, linewidths=1.05, alpha=0.82, zorder=2)
                self.ax_spec.add_collection(lc)

            drop_list = sorted(dropped)
            if drop_list:
                d_segs = [np.column_stack((wl, intens[:, i])) for i in drop_list]
                lc_d = LineCollection(d_segs, colors="#C00000", linewidths=0.9, linestyles="dotted", alpha=0.45, zorder=1)
                self.ax_spec.add_collection(lc_d)

            self.ax_spec.autoscale_view()

            t_end = (n_cyc - 1) * dt_min if n_cyc > 0 else 0.0
            self.ax_spec.set_title(
                f"{it_act['filename']} — Full Emission Spectrum Series (0 to {t_end:.0f} min, {len(kept_list)} kept)",
                fontsize=9.5,
                fontweight="bold",
                color="#1F4E78"
            )
            self.ax_spec.legend(loc="upper right", fontsize=7.5, framealpha=0.9)

        self.ax_spec.set_xlabel("Wavelength (nm)", fontsize=8.5)
        self.ax_spec.set_ylabel("Intensity (counts)", fontsize=8.5)
        self.ax_spec.tick_params(labelsize=8)
        self.ax_spec.grid(True, linestyle="--", alpha=0.4)

    def refresh_current_file_view(self, rebuild_table=True):
        if not self.selected_item_indices or self.active_item_idx is None:
            self.clear_point_table_and_plot()
            return

        try:
            dt_min, center_wl, half_width = self.get_numeric_params()
        except ValueError:
            return

        wl_min_target = center_wl - half_width
        wl_max_target = center_wl + half_width
        series_type = self.var_fit_series.get()

        it_act = self.items[self.active_item_idx]
        wl = it_act['wavelengths']
        intens = it_act['intensities']
        labels = it_act['labels']
        lmax_arr = it_act['lmax_all']
        n_cyc = it_act['n_cycles']
        dropped = it_act['dropped_set']
        mask = (wl >= wl_min_target) & (wl <= wl_max_target)

        if np.any(mask):
            raw_mean = np.mean(intens[mask, :], axis=0)
        else:
            raw_mean = np.full(n_cyc, np.nan)

        times = np.arange(n_cyc, dtype=float) * dt_min

        if rebuild_table:
            self._suppress_point_select_event = True
            try:
                for row_id in self.tree_points.get_children():
                    self.tree_points.delete(row_id)

                for i in range(n_cyc):
                    is_dropped = i in dropped
                    lmax_val = float(lmax_arr[i])
                    peak_shifted = not (wl_min_target <= lmax_val <= wl_max_target)

                    if is_dropped:
                        status_txt = "DROPPED"
                        tag = "dropped"
                    elif peak_shifted:
                        status_txt = "PEAK SHIFT"
                        tag = "peak_shift"
                    else:
                        status_txt = "OK"
                        tag = "normal"

                    int_str = f"{raw_mean[i]:.1f}" if not np.isnan(raw_mean[i]) else "Out of range"
                    self.tree_points.insert(
                        "",
                        tk.END,
                        iid=str(i),
                        values=(
                            i + 1,
                            labels[i],
                            f"{times[i]:.1f}",
                            int_str,
                            f"{lmax_val:.1f} nm",
                            status_txt
                        ),
                        tags=(tag,)
                    )

                if self.selected_cycle_idx is not None and self.tree_points.exists(str(self.selected_cycle_idx)):
                    self.tree_points.selection_set(str(self.selected_cycle_idx))
                    self.tree_points.focus(str(self.selected_cycle_idx))
            finally:
                self._suppress_point_select_event = False

        if self.selected_cycle_idx is not None and 0 <= self.selected_cycle_idx < n_cyc:
            sc = self.selected_cycle_idx
            self.lbl_active_spec_info.config(
                text=f"Selected spectrum: #{sc + 1} ({labels[sc]}, t = {times[sc]:.1f} min, λ_max = {lmax_arr[sc]:.1f} nm)",
                foreground="#C55A11"
            )
        else:
            self.lbl_active_spec_info.config(
                text=f"Active file: {it_act['filename']} (click any row to isolate its spectrum)",
                foreground="#1F4E78"
            )

        self._draw_top_spectra_panel(it_act, dt_min, wl_min_target, wl_max_target)

        self.ax.clear()

        if len(self.selected_item_indices) == 1:
            if np.any(mask):
                keep_idx = [i for i in range(n_cyc) if i not in dropped]
                drop_idx = sorted(dropped)

                if series_type == "Raw Mean (counts)":
                    y_all = raw_mean.copy()
                    y_label = "Raw Mean Intensity (counts)"
                elif series_type == "Raw - I0 (counts)":
                    ref_i0 = raw_mean[keep_idx[0]] if keep_idx else raw_mean[0]
                    y_all = raw_mean - ref_i0
                    y_label = "Delta Intensity I - I0 (counts)"
                else:
                    ref_i0 = raw_mean[keep_idx[0]] if keep_idx else raw_mean[0]
                    diff_all = raw_mean - ref_i0
                    max_kept = float(np.max(diff_all[keep_idx])) if keep_idx else float(np.max(diff_all))
                    y_all = diff_all / max_kept if max_kept != 0 else np.zeros_like(diff_all)
                    y_label = "Normalised Fluorescence (a.u.)"

                self.ax.plot(times, y_all, linestyle=":", linewidth=1.0, color="#B0B0B0", zorder=1)

                if keep_idx:
                    self.ax.plot(
                        times[keep_idx], y_all[keep_idx],
                        "-o", color="#1F4E78", markersize=5.0, linewidth=1.5,
                        label="Kept points", zorder=2
                    )

                if drop_idx:
                    self.ax.scatter(
                        times[drop_idx], y_all[drop_idx],
                        marker="x", s=70, linewidths=2.0, color="#C00000",
                        label="DROPPED", zorder=3
                    )

                if self.selected_cycle_idx is not None and 0 <= self.selected_cycle_idx < n_cyc:
                    sc = self.selected_cycle_idx
                    t_sc = times[sc]
                    y_sc = y_all[sc]
                    self.ax.axvline(t_sc, color="#C55A11", linestyle="--", linewidth=1.1, alpha=0.65, zorder=2)
                    self.ax.scatter(
                        [t_sc], [y_sc],
                        s=145, facecolors="#FFD966", edgecolors="#C55A11", linewidths=2.3,
                        zorder=6, label=f"Selected #{sc + 1} ({t_sc:.1f} min)"
                    )

                self.ax.scatter(
                    times, y_all, s=110, facecolors="none", edgecolors="none", picker=6, zorder=7
                )

                if self.var_show_numbers.get():
                    for idx_pt in range(n_cyc):
                        self.ax.annotate(
                            f"{idx_pt + 1}",
                            (times[idx_pt], y_all[idx_pt]),
                            textcoords="offset points",
                            xytext=(0, 6),
                            ha="center",
                            fontsize=7.5,
                            fontweight="bold",
                            color="#C55A11" if idx_pt == self.selected_cycle_idx else ("#C00000" if idx_pt in dropped else "#333333")
                        )

                fr = it_act.get('fit_result')
                if (
                    self.var_show_fits_overlay.get()
                    and fr is not None
                    and fr.get('series_type') == series_type
                    and len(keep_idx) > 1
                ):
                    spec = FIT_MODELS[fr['model_name']]
                    t_win = fr['t_win']
                    t_dense = np.linspace(float(np.min(t_win)), float(np.max(t_win)), 250)
                    y_dense = spec["func"](t_dense, *fr['popt'])
                    self.ax.plot(
                        t_dense, y_dense,
                        "--", color="#C55A11", linewidth=2.1,
                        label=f"Fit: {fr['model_name']} (R²={fr['r2']:.4f})", zorder=4
                    )

                self.ax.set_title(
                    f"Kinetics: {it_act['filename']} ({wl_min_target:.0f}–{wl_max_target:.0f} nm) | "
                    f"Kept: {len(keep_idx)}/{n_cyc} (click point to toggle)",
                    fontsize=9.5,
                    fontweight="bold",
                    color="#1F4E78"
                )
                self.ax.set_ylabel(y_label, fontsize=8.5)
                if drop_idx or self.selected_cycle_idx is not None or (fr is not None and self.var_show_fits_overlay.get()):
                    self.ax.legend(loc="lower right", fontsize=7.5, framealpha=0.9)
            else:
                self.ax.set_title(
                    f"Window {wl_min_target:.0f}–{wl_max_target:.0f} nm is outside measured spectrum!",
                    fontsize=9.5, color="#C00000"
                )
        else:
            y_label = "Normalised Fluorescence (a.u.)"
            for c_i, item_idx in enumerate(self.selected_item_indices):
                it_m = self.items[item_idx]
                wl_m = it_m['wavelengths']
                intens_m = it_m['intensities']
                n_cyc_m = it_m['n_cycles']
                dropped_m = it_m['dropped_set']
                keep_m = [k for k in range(n_cyc_m) if k not in dropped_m]
                mask_m = (wl_m >= wl_min_target) & (wl_m <= wl_max_target)

                if not np.any(mask_m) or not keep_m:
                    continue

                raw_m = np.mean(intens_m[mask_m, :][:, keep_m], axis=0)
                t_m = np.array(keep_m, dtype=float) * dt_min
                y_m, y_label, _ = compute_series_values(raw_m, series_type)
                col_hex = MULTI_CURVE_COLORS[c_i % len(MULTI_CURVE_COLORS)]

                fr_m = it_m.get('fit_result')
                has_fit = (
                    self.var_show_fits_overlay.get()
                    and fr_m is not None
                    and fr_m.get('series_type') == series_type
                    and len(keep_m) > 1
                )

                if has_fit:
                    self.ax.scatter(t_m, y_m, color=col_hex, s=22, alpha=0.75, zorder=2)
                    spec_m = FIT_MODELS[fr_m['model_name']]
                    t_win_m = fr_m['t_win']
                    t_dense_m = np.linspace(float(np.min(t_win_m)), float(np.max(t_win_m)), 200)
                    y_dense_m = spec_m["func"](t_dense_m, *fr_m['popt'])
                    short_mod = fr_m['model_name'].split()[0]
                    self.ax.plot(
                        t_dense_m, y_dense_m, "-", color=col_hex, linewidth=2.0, zorder=3,
                        label=f"{it_m['filename']} ({short_mod}, R²={fr_m['r2']:.3f})"
                    )
                else:
                    self.ax.plot(
                        t_m, y_m, "-o", color=col_hex, markersize=4.0, linewidth=1.5, zorder=2,
                        label=it_m['filename']
                    )

                if self.var_show_numbers.get():
                    for k_orig, tx, ty in zip(keep_m, t_m, y_m):
                        self.ax.annotate(
                            f"{k_orig + 1}",
                            (tx, ty),
                            textcoords="offset points",
                            xytext=(0, 5),
                            ha="center",
                            fontsize=7.0,
                            color=col_hex
                        )

            self.ax.set_title(
                f"Overlay Comparison: {len(self.selected_item_indices)} Selected Curves "
                f"({wl_min_target:.0f}–{wl_max_target:.0f} nm)",
                fontsize=9.5,
                fontweight="bold",
                color="#1F4E78"
            )
            self.ax.set_ylabel(y_label, fontsize=8.5)
            self.ax.legend(loc="best", fontsize=7.5, framealpha=0.9)

        self.ax.set_xlabel("Time (min)", fontsize=8.5)
        self.ax.tick_params(labelsize=8)
        self.ax.grid(True, linestyle="--", alpha=0.4)
        self.fig.subplots_adjust(left=0.13, right=0.97, top=0.93, bottom=0.09)
        self.canvas.draw_idle()

    # -------------------------------------------------------------------------
    # PANEL 5 EXPORT
    # -------------------------------------------------------------------------
    def on_choose_save_folder(self):
        init_d = self.var_save_parent.get().strip() or self.last_browse_dir
        chosen = filedialog.askdirectory(
            title="Select Parent Directory for Evaluated Excel Output",
            initialdir=init_d
        )
        if chosen:
            self.var_save_parent.set(os.path.normpath(chosen))

    def on_export_all(self):
        if not self.items:
            messagebox.showwarning("No Files Loaded", "Please add at least one .txt/.csv file first.")
            return

        try:
            dt_min, center_wl, half_width = self.get_numeric_params()
        except ValueError as e:
            messagebox.showerror("Invalid Parameters", str(e))
            return

        filter_desc = self._get_filter_description()
        parent_dir = self.var_save_parent.get().strip()
        if not parent_dir:
            parent_dir = os.path.dirname(self.items[0]['filepath'])
            self.var_save_parent.set(parent_dir)

        if not os.path.isdir(parent_dir):
            messagebox.showerror("Invalid Folder", f"Save folder does not exist:\n{parent_dir}")
            return

        subfolder_base = self.var_subfolder.get().strip() or "Evaluated_Excel"
        output_dir = get_unique_output_dir(parent_dir, subfolder_base)
        os.makedirs(output_dir, exist_ok=True)

        fit_series = self.var_fit_series.get()
        fit_model = self.var_fit_model.get()

        used_names = {}
        clean_datasets = []
        try:
            for it in self.items:
                base = it['filename']
                if base not in used_names:
                    used_names[base] = 1
                    export_name = base
                else:
                    used_names[base] += 1
                    export_name = f"{base}_{used_names[base]}"

                clean_ds = build_clean_dataset(
                    it, export_name, dt_min, center_wl, half_width,
                    fit_series, fit_model, fit_kwargs=self.last_fit_kwargs
                )
                clean_datasets.append(clean_ds)
                create_individual_excel(
                    clean_ds, dt_min, center_wl, half_width, filter_desc, output_dir
                )

            master_path = create_origin_master_excel(
                clean_datasets, dt_min, center_wl, half_width,
                filter_desc, fit_series, fit_model, output_dir
            )
        except Exception as exc:
            messagebox.showerror("Evaluation Error", f"Failed during Excel export:\n\n{exc}")
            self.var_status.set("Export failed.")
            return

        fit_note = f" | Fit: {fit_model} on {fit_series}" if fit_model != "None" else ""
        self.var_status.set(f"Exported {len(clean_datasets)} file(s) -> {output_dir}{fit_note}")
        messagebox.showinfo(
            "Evaluation Complete",
            f"Successfully evaluated {len(clean_datasets)} file(s)!\n\n"
            f"Output folder:\n{output_dir}\n\n"
            f"Generated files:\n"
            f"• {len(clean_datasets)} individual workbook(s) (*_evaluated.xlsx)\n"
            f"• 1 OriginPro master workbook ({os.path.basename(master_path)})"
        )


def main():
    root = tk.Tk()
    app = FastKineticsApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
