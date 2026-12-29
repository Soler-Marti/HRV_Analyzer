#!/usr/bin/env python3
"""
hrv_pipeline.py — Pipeline completo de análisis HRV desde archivos .qul (WIMU/SPRO)
===================================================================================
Lee archivos .qul de sesiones WIMU/SPRO, segmenta automáticamente las ventanas de
3 minutos PRE y POST entrenamiento aplicando márgenes de seguridad de 15 segundos:
  - PRE : 3 minutos terminando 15 segundos ANTES del inicio de la subida de pulsaciones.
  - POST: 3 minutos comenzando 15 segundos DESPUÉS de completarse la bajada de pulsaciones.

Calcula todas las métricas de FC y VFC equivalentes a SPRO (HRV 2):
  Duration, HR max, HR min, HR avg, Normal %, Unknow %, PVC %, AvRR(ms), SDNN(ms),
  RMSSD(ms), SDSD(ms), STD HR (bpm), pNN50 %, pNN20 %, SD1 (ms), SD2 (ms), SS,
  R-S|Ps, Ln (RMSSD), VLF Peak, LF Peak, HF Peak, VLF Power, LF Power, HF Power, LF/HF.

Exporta Excel (.xlsx) multioja, CSV (.csv) y gráficas de verificación (.png).
"""

from __future__ import annotations

import argparse
import csv
import math
import sys
# Evitar UnicodeEncodeError cuando se ejecuta por doble clic en CMD (cp850)
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from qul_parser import (
    DeviceInfo,
    HRMSample,
    Sensor,
    extract_hrm_samples,
    find_hrm_channel_code,
    parse_binary_records,
    parse_xml_header,
)

try:
    import numpy as np
    HAS_NUMPY = True
except ImportError:
    HAS_NUMPY = False
    print("⚠ numpy no instalado. Instala con: pip install numpy")

try:
    from scipy import interpolate, signal
    HAS_SCIPY = True
except ImportError:
    HAS_SCIPY = False
    print("⚠ scipy no instalado. No se calcularán métricas espectrales (VLF/LF/HF).")
    print("  Instala con: pip install scipy")

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False
    print("⚠ openpyxl no instalado. Instala con: pip install openpyxl")

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    HAS_MATPLOTLIB = True
except ImportError:
    HAS_MATPLOTLIB = False


# ═══════════════════════════════════════════════════
# Constantes y configuración
# ═══════════════════════════════════════════════════

RR_MIN_MS = 300.0            # ~200 bpm
RR_MAX_MS = 2000.0           # ~30 bpm
WINDOW_DURATION_S = 180.0    # 3 minutos exactos
SAFETY_BUFFER_S = 15.0       # Margen de 15 s antes de subida PRE y 15 s después de bajada POST
MIN_VALID_RR_PERCENT = 75.0
ARTIFACT_THRESHOLD_PERCENT = 20.0


# ═══════════════════════════════════════════════════
# Estructuras de datos
# ═══════════════════════════════════════════════════

@dataclass
class QualityReport:
    """Informe de calidad y porcentajes de latidos (Normal %, Unknow %, PVC %)."""
    total_rr_records: int = 0
    valid_rr_count: int = 0          # No-NaN recibidos
    clean_rr_count: int = 0          # Normales finales (tras filtrar rango y artefactos)
    nan_rr_count: int = 0            # Sin latido / perdidos
    out_of_range_count: int = 0      # Fuera de 300-2000 ms
    artifact_count: int = 0          # Ectópicos / saltos > 20% (PVC)
    duration_s: float = 0.0
    duration_ok: bool = False
    quality_ok: bool = False
    normal_pct: float = 0.0          # Normal %
    unknow_pct: float = 0.0          # Unknow % (NaN + fuera de rango)
    pvc_pct: float = 0.0             # PVC % (artefactos >20%)
    valid_percent: float = 0.0       # % de RR limpios sobre no-NaN
    warnings: List[str] = field(default_factory=list)


@dataclass
class HRVMetrics:
    """Métricas completas de FC y VFC (equivalentes a SPRO HRV 2)."""
    # Frecuencia Cardíaca y duración
    duration_s: float = 0.0
    hr_max: float = float("nan")
    hr_min: float = float("nan")
    hr_avg: float = float("nan")
    std_hr: float = float("nan")

    # Calidad de latidos (estilo SPRO)
    normal_pct: float = float("nan")
    unknow_pct: float = float("nan")
    pvc_pct: float = float("nan")

    # Dominio temporal
    av_rr: float = float("nan")       # AvRR (ms)
    sdnn: float = float("nan")        # SDNN (ms)
    rmssd: float = float("nan")       # RMSSD (ms)
    sdsd: float = float("nan")        # SDSD (ms)
    pnn50: float = float("nan")       # pNN50 %
    pnn20: float = float("nan")       # pNN20 %
    nn50: int = 0
    nn20: int = 0
    cv_rr: float = float("nan")

    # No lineales / Poincaré & Índices Naranjo Orellana (SPRO)
    sd1: float = float("nan")         # SD1 (ms)
    sd2: float = float("nan")         # SD2 (ms)
    ss: float = float("nan")          # Stress Score = 1000 / SD2
    r_s_ps: float = float("nan")      # R-S|Ps = SS / SD1
    ln_rmssd: float = float("nan")    # Ln (RMSSD)

    # Dominio frecuencial (Welch 4 Hz, NFFT=1024 -> df = 0.00391 Hz)
    vlf_peak: float = float("nan")    # VLF Peak (Hz)
    lf_peak: float = float("nan")     # LF Peak (Hz)
    hf_peak: float = float("nan")     # HF Peak (Hz)
    vlf_power: float = float("nan")   # VLF Power (ms^2)
    lf_power: float = float("nan")    # LF Power (ms^2)
    hf_power: float = float("nan")    # HF Power (ms^2)
    lf_hf: float = float("nan")       # LF/HF

    # Conteos y metadatos
    n_beats: int = 0
    n_rr_valid: int = 0
    filename: str = ""
    device_name: str = ""
    player_name: str = ""
    window_label: str = ""            # "PRE", "POST", "FULL"
    window_start_s: float = 0.0
    window_end_s: float = 0.0


@dataclass
class SessionComparison:
    """Resultado completo de una sesión con PRE y POST emparejados."""
    filename: str
    subject_id: str
    device_name: str
    total_duration_s: float

    pre_window: Tuple[float, float] = (0.0, 0.0)
    post_window: Tuple[float, float] = (0.0, 0.0)
    t_rise_detected: float = float("nan")
    t_drop_detected: float = float("nan")

    pre_metrics: Optional[HRVMetrics] = None
    post_metrics: Optional[HRVMetrics] = None
    pre_quality: Optional[QualityReport] = None
    post_quality: Optional[QualityReport] = None

    diffs: Dict[str, Tuple[float, float]] = field(default_factory=dict)  # metric -> (diff, pct)
    warnings: List[str] = field(default_factory=list)
    plot_path: Optional[Path] = None


# ═══════════════════════════════════════════════════
# Utilidades de tiempo
# ═══════════════════════════════════════════════════

def parse_time_to_seconds(val: Optional[str]) -> Optional[float]:
    """Convierte '7:30', '7.5', '450', '450s' a segundos en float."""
    if val is None:
        return None
    val = str(val).strip().lower().replace("s", "")
    if ":" in val:
        parts = val.split(":")
        if len(parts) == 2:
            return float(parts[0]) * 60.0 + float(parts[1])
        elif len(parts) == 3:
            return float(parts[0]) * 3600.0 + float(parts[1]) * 60.0 + float(parts[2])
    return float(val) * 60.0 if "." in val and float(val) < 180 else float(val)


def fmt_min_sec(seconds: float) -> str:
    """Formatea segundos como MM:SS."""
    if math.isnan(seconds):
        return "--:--"
    m = int(seconds // 60)
    s = int(round(seconds % 60))
    if s == 60:
        m += 1
        s = 0
    return f"{m:02d}:{s:02d}"


def fmt_hms(seconds: float) -> str:
    """Formatea segundos como HH:MM:SS (estilo SPRO Duration)."""
    if math.isnan(seconds):
        return "00:00:00"
    total = int(round(seconds))
    h = total // 3600
    m = (total % 3600) // 60
    s = total % 60
    return f"{h:02d}:{m:02d}:{s:02d}"


# ═══════════════════════════════════════════════════
# Detección precisa de ventanas PRE y POST (con margen de 15 s)
# ═══════════════════════════════════════════════════

def detect_session_windows(
    times_s: np.ndarray,
    hrs: np.ndarray,
    buffer_s: float = SAFETY_BUFFER_S,
    window_s: float = WINDOW_DURATION_S,
) -> Tuple[Tuple[float, float], Tuple[float, float], Dict[str, float]]:
    """
    Detecta con precisión las ventanas de 3 minutos PRE y POST:
      - PRE : Localiza el valle de reposo basal inicial y detecta el instante exacto
              donde las pulsaciones comienzan a subir al arrancar la sesión (t_rise).
              Aplica margen de seguridad de 15 s ANTES de la subida:
              [t_rise - 15s - 180s,  t_rise - 15s].
      - POST: Localiza el valle de recuperación final y detecta el instante exacto
              donde concluye la bajada de pulsaciones al tumbarse tras la sesión (t_drop).
              Aplica margen de seguridad de 15 s DESPUÉS de la bajada:
              [t_drop + 15s,  t_drop + 15s + 180s].
    """
    info_meta: Dict[str, float] = {}
    total_dur = float(times_s[-1] - times_s[0])

    if total_dur < 420.0:
        pre_win = (float(times_s[0]), float(min(times_s[-1], times_s[0] + window_s)))
        post_win = (float(max(times_s[0], times_s[-1] - window_s)), float(times_s[-1]))
        info_meta["t_rise"] = pre_win[1]
        info_meta["t_drop"] = post_win[0]
        return pre_win, post_win, info_meta

    # Rejilla uniforme de 1 segundo para detección precisa de bordes sin sesgo de muestreo
    t_grid = np.arange(times_s[0], times_s[-1], 1.0)
    hr_grid = np.interp(t_grid, times_s, hrs)

    # Suavizado ligero (5 s) para borde exacto y medio (15 s) para confirmar tendencia
    hr_5s = np.convolve(hr_grid, np.ones(5) / 5.0, mode="same")
    hr_15s = np.convolve(hr_grid, np.ones(15) / 15.0, mode="same")
    hr_5s[:3] = hr_grid[:3]
    hr_5s[-3:] = hr_grid[-3:]
    hr_15s[:8] = hr_grid[:8]
    hr_15s[-8:] = hr_grid[-8:]

    # ── 1. DETECCIÓN DE PRE ──
    t_init_max = min(1500.0, total_dur * 0.35)
    n_init = int(min(len(t_grid), t_init_max))

    # A. Valle de reposo más bajo y estable de 3 min en la fase inicial
    best_v = 0
    min_v_cost = 1e9
    for i in range(0, max(1, n_init - int(window_s)), 5):
        seg = hr_grid[i : i + int(window_s)]
        cost = float(seg.mean() + seg.std() * 0.8)
        if cost < min_v_cost:
            min_v_cost = cost
            best_v = i

    v_seg = hr_grid[best_v : best_v + int(window_s)]
    v_med = float(np.median(v_seg))
    v_std = float(np.std(v_seg))

    # B. Confirmar subida real de la sesión tras el inicio del valle
    confirm_thresh = v_med + max(8.0, 2.5 * v_std)
    n_search_rise = int(min(len(t_grid) - 35, total_dur * 0.45))
    confirm_idx: Optional[int] = None
    for i in range(best_v + 30, n_search_rise):
        if np.all(hr_15s[i : i + 30] > confirm_thresh):
            confirm_idx = i
            break

    # C. Retroceder sobre hr_5s hasta el instante exacto en que empieza a subir
    if confirm_idx is not None:
        edge_thresh = v_med + max(2.5, 1.0 * v_std)
        rise_start_idx = confirm_idx
        for j in range(confirm_idx, max(best_v, confirm_idx - 120), -1):
            if hr_5s[j] <= edge_thresh:
                rise_start_idx = j
                break
        t_rise_start = float(t_grid[rise_start_idx])
    else:
        t_rise_start = float(t_grid[best_v] + window_s + buffer_s)

    # Aplicar margen de seguridad de 15 segundos ANTES de la subida
    pre_end = max(window_s, t_rise_start - buffer_s)
    pre_start = max(0.0, pre_end - window_s)
    pre_window = (pre_start, pre_end)
    info_meta["t_rise"] = t_rise_start
    info_meta["pre_valley_hr"] = v_med

    # ── 2. DETECCIÓN DE POST ──
    t_final_min = max(total_dur * 0.65, total_dur - 1600.0)
    idx_final_min = int(t_final_min)

    # A. Meseta/valle de recuperación más estable al final de la sesión
    best_p = max(idx_final_min, len(t_grid) - int(window_s) - 1)
    min_p_cost = 1e9
    for i in range(idx_final_min, max(idx_final_min + 1, len(t_grid) - int(window_s)), 5):
        seg = hr_grid[i : i + int(window_s)]
        cost = float(seg.mean() + seg.std() * 1.5)
        if cost < min_p_cost:
            min_p_cost = cost
            best_p = i

    p_seg = hr_grid[best_p : best_p + int(window_s)]
    p_med = float(np.median(p_seg))
    p_std = float(np.std(p_seg))

    # B. Buscar hacia atrás el último punto activo elevado antes de la recuperación
    elev_thresh = p_med + max(8.0, 2.5 * p_std)
    last_active_idx: Optional[int] = None
    for i in range(best_p, max(int(total_dur * 0.4), best_p - 900), -1):
        if hr_15s[i] > elev_thresh:
            last_active_idx = i
            break

    # C. Avanzar desde el último punto activo bajando la pendiente hasta estabilizarse en el valle
    if last_active_idx is not None:
        drop_thresh = p_med + max(3.5, 1.2 * p_std)
        stay_thresh = p_med + max(6.0, 2.0 * p_std)
        drop_end_idx = best_p
        for j in range(last_active_idx, min(len(t_grid) - 35, best_p + 60)):
            if hr_5s[j] <= drop_thresh and float(hr_grid[j : j + 30].mean()) <= stay_thresh:
                drop_end_idx = j
                break
        t_drop_end = float(t_grid[drop_end_idx])
    else:
        t_drop_end = float(t_grid[best_p] - buffer_s)

    # Aplicar margen de seguridad de 15 segundos DESPUÉS de completarse la bajada
    post_start = t_drop_end + buffer_s
    if post_start + window_s > times_s[-1]:
        post_start = max(0.0, float(times_s[-1]) - window_s)
    post_end = post_start + window_s
    post_window = (post_start, post_end)
    info_meta["t_drop"] = t_drop_end
    info_meta["post_valley_hr"] = p_med

    return pre_window, post_window, info_meta


# ═══════════════════════════════════════════════════
# Filtrado de intervalos RR y cálculo de métricas (SPRO HRV 2)
# ═══════════════════════════════════════════════════

def filter_rr_intervals(
    samples: List[HRMSample],
    rr_min: float = RR_MIN_MS,
    rr_max: float = RR_MAX_MS,
    artifact_pct: float = ARTIFACT_THRESHOLD_PERCENT,
) -> Tuple[List[float], QualityReport]:
    """
    Filtra intervalos RR y clasifica latidos como Normal %, Unknow % y PVC %.
    """
    report = QualityReport()
    report.total_rr_records = len(samples)

    if not samples:
        report.warnings.append("Sin datos HRM")
        return [], report

    report.duration_s = (samples[-1].timestamp_ms - samples[0].timestamp_ms) / 1000.0
    report.duration_ok = abs(report.duration_s - WINDOW_DURATION_S) <= 30.0

    all_rr: List[float] = []
    for s in samples:
        if not math.isnan(s.rr_interval):
            all_rr.append(s.rr_interval)
        else:
            report.nan_rr_count += 1

    report.valid_rr_count = len(all_rr)

    # Filtrar fuera de rango fisiológico (300 - 2000 ms)
    physiological_rr: List[float] = []
    for rr in all_rr:
        if rr_min <= rr <= rr_max:
            physiological_rr.append(rr)
        else:
            report.out_of_range_count += 1

    # Filtrar artefactos/ectópicos usando mediana móvil local (±5 latidos, estilo Kubios/SPRO)
    # Evita quedar bloqueado si el primer intervalo de la ventana es un artefacto
    clean_rr: List[float] = []
    n_phys = len(physiological_rr)
    if n_phys > 0:
        phys_arr = np.array(physiological_rr, dtype=np.float64)
        half_w = 5
        for i, rr in enumerate(physiological_rr):
            lo = max(0, i - half_w)
            hi = min(n_phys, i + half_w + 1)
            local_med = float(np.median(phys_arr[lo:hi]))
            diff_pct = abs(rr - local_med) / local_med * 100.0 if local_med > 0 else 100.0
            if diff_pct <= artifact_pct:
                clean_rr.append(rr)
            else:
                report.artifact_count += 1

    report.clean_rr_count = len(clean_rr)

    # Porcentajes estilo SPRO: Normal %, Unknow %, PVC %
    # Nota: en registros HRM los NaN son paquetes sin nuevo latido, pero también
    # evaluamos sobre el total de paquetes recibidos con latido/rango
    denom = report.valid_rr_count if report.valid_rr_count > 0 else report.total_rr_records
    if denom > 0:
        report.normal_pct = report.clean_rr_count / denom * 100.0
        report.unknow_pct = report.out_of_range_count / denom * 100.0
        report.pvc_pct = report.artifact_count / denom * 100.0
        report.valid_percent = report.normal_pct
    report.quality_ok = report.valid_percent >= MIN_VALID_RR_PERCENT

    if not report.quality_ok:
        report.warnings.append(
            f"Calidad baja: {report.normal_pct:.1f}% latidos normales (mínimo {MIN_VALID_RR_PERCENT:.0f}%)"
        )
    if report.pvc_pct > 5.0:
        report.warnings.append(f"Artefactos/PVC elevados: {report.pvc_pct:.1f}%")

    return clean_rr, report


def compute_frequency_domain(rr_ms: np.ndarray, fs: float = 4.0) -> Dict[str, float]:
    """
    Calcula las variables espectrales idénticas a SPRO HRV 2:
      - VLF (0.003 - 0.04 Hz): Peak (Hz) y Power (ms^2)
      - LF  (0.04  - 0.15 Hz): Peak (Hz) y Power (ms^2)
      - HF  (0.15  - 0.40 Hz): Peak (Hz) y Power (ms^2)
      - LF/HF
    Interpolación spline cúbica a 4 Hz + método de Welch con NFFT=1024
    (resolución espectral df = 4/1024 = 0.00390625 Hz).
    """
    res = {
        "vlf_peak": float("nan"), "lf_peak": float("nan"), "hf_peak": float("nan"),
        "vlf_power": float("nan"), "lf_power": float("nan"), "hf_power": float("nan"),
        "lf_hf": float("nan"),
    }
    if not HAS_NUMPY or not HAS_SCIPY or len(rr_ms) < 20:
        return res

    t_rr = np.cumsum(rr_ms) / 1000.0
    t_rr -= t_rr[0]
    if t_rr[-1] < 30.0:
        return res

    t_interp = np.arange(0.0, t_rr[-1], 1.0 / fs)
    if len(t_interp) < 64:
        return res

    try:
        cs = interpolate.CubicSpline(t_rr, rr_ms)
        rr_interp = cs(t_interp)
    except Exception:
        rr_interp = np.interp(t_interp, t_rr, rr_ms)

    rr_detrended = signal.detrend(rr_interp, type="linear")

    nperseg = min(len(rr_detrended), 512)
    nfft = max(1024, nperseg)
    freqs, psd = signal.welch(
        rr_detrended,
        fs=fs,
        window="hann",
        nperseg=nperseg,
        noverlap=nperseg // 2,
        nfft=nfft,
        scaling="density",
    )

    vlf_mask = (freqs >= 0.003) & (freqs < 0.04)
    lf_mask = (freqs >= 0.04) & (freqs < 0.15)
    hf_mask = (freqs >= 0.15) & (freqs <= 0.40)

    def _band(mask: np.ndarray) -> Tuple[float, float]:
        if mask.sum() < 1:
            return float("nan"), float("nan")
        f_b = freqs[mask]
        p_b = psd[mask]
        peak = float(f_b[int(np.argmax(p_b))])
        if len(f_b) > 1:
            trapz_fn = np.trapezoid if hasattr(np, "trapezoid") else np.trapz
            power = float(trapz_fn(p_b, f_b))
        else:
            power = float(p_b[0] * (freqs[1] - freqs[0]))
        return peak, power

    res["vlf_peak"], res["vlf_power"] = _band(vlf_mask)
    res["lf_peak"], res["lf_power"] = _band(lf_mask)
    res["hf_peak"], res["hf_power"] = _band(hf_mask)

    if res["hf_power"] and res["hf_power"] > 0 and not math.isnan(res["lf_power"]):
        res["lf_hf"] = res["lf_power"] / res["hf_power"]

    return res


def calculate_hrv_metrics(
    rr_intervals: List[float],
    quality: Optional[QualityReport] = None,
    filename: str = "",
    device_name: str = "",
    player_name: str = "",
    window_label: str = "",
    window_start_s: float = 0.0,
    window_end_s: float = 0.0,
) -> HRVMetrics:
    """Calcula todas las métricas de FC y VFC equivalentes a SPRO (HRV 2)."""
    m = HRVMetrics(
        filename=filename,
        device_name=device_name,
        player_name=player_name,
        window_label=window_label,
        window_start_s=window_start_s,
        window_end_s=window_end_s,
        duration_s=window_end_s - window_start_s if window_end_s > window_start_s else 0.0,
    )

    if quality is not None:
        m.normal_pct = quality.normal_pct
        m.unknow_pct = quality.unknow_pct
        m.pvc_pct = quality.pvc_pct

    if len(rr_intervals) < 5:
        return m

    rr_arr = np.array(rr_intervals, dtype=np.float64)
    n = len(rr_arr)
    m.n_rr_valid = n
    if m.duration_s <= 0:
        m.duration_s = float(np.sum(rr_arr) / 1000.0)

    # ── Dominio temporal ──
    m.av_rr = float(np.mean(rr_arr))
    m.sdnn = float(np.std(rr_arr, ddof=1))

    hr_arr = 60000.0 / rr_arr
    m.hr_avg = float(np.mean(hr_arr))
    m.hr_min = float(np.min(hr_arr))
    m.hr_max = float(np.max(hr_arr))
    m.std_hr = float(np.std(hr_arr, ddof=1))
    m.n_beats = n

    diffs = np.diff(rr_arr)
    abs_diffs = np.abs(diffs)

    m.rmssd = float(np.sqrt(np.mean(diffs ** 2)))
    m.sdsd = float(np.std(diffs, ddof=1)) if len(diffs) > 1 else float("nan")
    m.nn50 = int(np.sum(abs_diffs > 50.0))
    m.pnn50 = float(m.nn50 / len(diffs) * 100.0) if len(diffs) > 0 else 0.0
    m.nn20 = int(np.sum(abs_diffs > 20.0))
    m.pnn20 = float(m.nn20 / len(diffs) * 100.0) if len(diffs) > 0 else 0.0
    m.cv_rr = float(m.sdnn / m.av_rr * 100.0) if m.av_rr > 0 else 0.0

    # ── No lineales: Poincaré (SD1, SD2) + Naranjo Orellana (SS, R-S|Ps) + Ln(RMSSD) ──
    if not math.isnan(m.sdsd):
        m.sd1 = float(m.sdsd / math.sqrt(2.0))
        sd2_sq = 2.0 * (m.sdnn ** 2) - 0.5 * (m.sdsd ** 2)
        m.sd2 = float(math.sqrt(max(0.0, sd2_sq)))
        if m.sd2 > 0:
            m.ss = float(1000.0 / m.sd2)
        if m.sd1 > 0 and not math.isnan(m.ss):
            m.r_s_ps = float(m.ss / m.sd1)

    if m.rmssd > 0:
        m.ln_rmssd = float(math.log(m.rmssd))

    # ── Dominio frecuencial (VLF, LF, HF Peak & Power, LF/HF) ──
    freq = compute_frequency_domain(rr_arr, fs=4.0)
    m.vlf_peak = freq["vlf_peak"]
    m.lf_peak = freq["lf_peak"]
    m.hf_peak = freq["hf_peak"]
    m.vlf_power = freq["vlf_power"]
    m.lf_power = freq["lf_power"]
    m.hf_power = freq["hf_power"]
    m.lf_hf = freq["lf_hf"]

    return m


def extract_window_samples(
    samples: List[HRMSample], t_start_s: float, t_end_s: float
) -> List[HRMSample]:
    """Extrae las muestras comprendidas dentro de [t_start_s, t_end_s]."""
    if not samples:
        return []
    t0 = samples[0].timestamp_ms
    w_start_ms = t0 + int(t_start_s * 1000.0)
    w_end_ms = t0 + int(t_end_s * 1000.0)
    return [s for s in samples if w_start_ms <= s.timestamp_ms <= w_end_ms]


# ═══════════════════════════════════════════════════
# Generación de gráfico visual PNG
# ═══════════════════════════════════════════════════

def plot_session_segmentation(
    times_s: np.ndarray,
    hrs: np.ndarray,
    pre_win: Tuple[float, float],
    post_win: Tuple[float, float],
    pre_m: HRVMetrics,
    post_m: HRVMetrics,
    output_path: Path,
    t_rise: Optional[float] = None,
    t_drop: Optional[float] = None,
    title: str = "",
    buffer_s: float = SAFETY_BUFFER_S,
) -> None:
    """Genera gráfica con la curva de FC, marcas de subida/bajada y zonas PRE/POST."""
    if not HAS_MATPLOTLIB:
        return

    buf_int = int(round(buffer_s))
    plt.figure(figsize=(15, 6.5))
    times_min = times_s / 60.0

    plt.plot(times_min, hrs, color="#2B3A42", linewidth=1.1, alpha=0.85, label="FC (bpm)")

    # Zona PRE (Verde)
    plt.axvspan(
        pre_win[0] / 60.0, pre_win[1] / 60.0,
        color="#2ECC71", alpha=0.35,
        label=(
            f"PRE 3 min ({fmt_min_sec(pre_win[0])}-{fmt_min_sec(pre_win[1])}, -{buf_int}s margen)\n"
            f"  HR: {pre_m.hr_avg:.1f} bpm | RMSSD: {pre_m.rmssd:.1f} ms | "
            f"Ln: {pre_m.ln_rmssd:.2f} | SS: {pre_m.ss:.1f}"
        ),
    )

    # Zona POST (Azul)
    plt.axvspan(
        post_win[0] / 60.0, post_win[1] / 60.0,
        color="#3498DB", alpha=0.35,
        label=(
            f"POST 3 min ({fmt_min_sec(post_win[0])}-{fmt_min_sec(post_win[1])}, +{buf_int}s margen)\n"
            f"  HR: {post_m.hr_avg:.1f} bpm | RMSSD: {post_m.rmssd:.1f} ms | "
            f"Ln: {post_m.ln_rmssd:.2f} | SS: {post_m.ss:.1f}"
        ),
    )

    # Líneas exactas de subida PRE y bajada POST
    if t_rise is not None and not math.isnan(t_rise):
        plt.axvline(
            t_rise / 60.0, color="#E74C3C", linestyle="--", linewidth=1.2, alpha=0.85,
            label=f"Inicio subida PRE ({fmt_min_sec(t_rise)})"
        )
    if t_drop is not None and not math.isnan(t_drop):
        plt.axvline(
            t_drop / 60.0, color="#8E44AD", linestyle="--", linewidth=1.2, alpha=0.85,
            label=f"Fin bajada POST ({fmt_min_sec(t_drop)})"
        )

    plt.title(
        title or f"Segmentación HRV: PRE (-{buf_int} s antes subida) y POST (+{buf_int} s tras bajada)",
        fontsize=13, fontweight="bold", pad=12,
    )
    plt.xlabel("Tiempo de sesión (minutos)", fontsize=11)
    plt.ylabel("Frecuencia Cardíaca (bpm)", fontsize=11)
    plt.grid(True, linestyle=":", alpha=0.6)
    plt.legend(loc="upper right", framealpha=0.92, fontsize=9)

    plt.tight_layout()
    try:
        if output_path.exists():
            try:
                output_path.unlink()
            except OSError:
                pass
        plt.savefig(output_path, dpi=200)
    except OSError:
        alt_path = output_path.with_name(f"{output_path.stem}_nuevo.png")
        plt.savefig(alt_path, dpi=200)
    finally:
        plt.close()


# ═══════════════════════════════════════════════════
# Procesamiento de una sesión continua completa
# ═══════════════════════════════════════════════════

DIFF_KEYS = [
    ("hr_avg", "HR avg"),
    ("hr_max", "HR max"),
    ("hr_min", "HR min"),
    ("av_rr", "AvRR(ms)"),
    ("sdnn", "SDNN(ms)"),
    ("rmssd", "RMSSD(ms)"),
    ("sdsd", "SDSD(ms)"),
    ("std_hr", "STD HR"),
    ("pnn50", "pNN50 %"),
    ("pnn20", "pNN20 %"),
    ("sd1", "SD1(ms)"),
    ("sd2", "SD2(ms)"),
    ("ss", "SS"),
    ("r_s_ps", "R-S|Ps"),
    ("ln_rmssd", "Ln(RMSSD)"),
    ("vlf_power", "VLF Power"),
    ("lf_power", "LF Power"),
    ("hf_power", "HF Power"),
    ("lf_hf", "LF/HF"),
]


def process_session_file(
    filepath: Path,
    pre_start_s: Optional[float] = None,
    post_start_s: Optional[float] = None,
    output_dir: Optional[Path] = None,
    generate_plot: bool = True,
    buffer_s: float = SAFETY_BUFFER_S,
) -> SessionComparison:
    """Procesa un archivo .qul continuo separando PRE (-buffer_s antes subida) y POST (+buffer_s tras bajada)."""
    print(f"\n{'─' * 72}")
    print(f"  Analizando sesión completa: {filepath.name}")
    print(f"{'─' * 72}")

    data = filepath.read_bytes()
    info, sensors, bstart = parse_xml_header(data)
    hrm_code = find_hrm_channel_code(sensors)
    if hrm_code == -1:
        raise ValueError(f"No se encontró sensor HRM en {filepath.name}")

    records = parse_binary_records(data, bstart, {hrm_code})
    samples = extract_hrm_samples(records, hrm_code)
    if len(samples) < 50:
        raise ValueError(f"El archivo {filepath.name} tiene muy pocas muestras HRM ({len(samples)})")

    t0 = samples[0].timestamp_ms
    times_s = np.array([(s.timestamp_ms - t0) / 1000.0 for s in samples])
    hrs = np.array([s.heart_rate for s in samples])
    total_dur_s = float(times_s[-1] - times_s[0])

    print(f"  Dispositivo: {info.name} | Sujeto: {info.player_name or filepath.stem}")
    print(f"  Duración sesión: {total_dur_s / 60.0:.1f} min ({total_dur_s:.0f} s)")

    # 1. Determinar ventanas PRE y POST
    t_rise_det = float("nan")
    t_drop_det = float("nan")
    if pre_start_s is not None and post_start_s is not None:
        pre_win = (pre_start_s, pre_start_s + WINDOW_DURATION_S)
        post_win = (post_start_s, post_start_s + WINDOW_DURATION_S)
        print(f"  [Manual] PRE : {fmt_min_sec(pre_win[0])} - {fmt_min_sec(pre_win[1])}")
        print(f"  [Manual] POST: {fmt_min_sec(post_win[0])} - {fmt_min_sec(post_win[1])}")
    else:
        auto_pre, auto_post, meta = detect_session_windows(times_s, hrs, buffer_s=buffer_s)
        t_rise_det = meta.get("t_rise", float("nan"))
        t_drop_det = meta.get("t_drop", float("nan"))
        pre_win = (pre_start_s, pre_start_s + WINDOW_DURATION_S) if pre_start_s is not None else auto_pre
        post_win = (post_start_s, post_start_s + WINDOW_DURATION_S) if post_start_s is not None else auto_post
        buf_int = int(round(buffer_s))
        print(
            f"  [OK] PRE  (3 min, -{buf_int}s antes de subida @{fmt_min_sec(t_rise_det)}): "
            f"{fmt_min_sec(pre_win[0])} a {fmt_min_sec(pre_win[1])}"
        )
        print(
            f"  [OK] POST (3 min, +{buf_int}s tras bajada   @{fmt_min_sec(t_drop_det)}): "
            f"{fmt_min_sec(post_win[0])} a {fmt_min_sec(post_win[1])}"
        )

    # 2. Calcular PRE
    pre_samples = extract_window_samples(samples, pre_win[0], pre_win[1])
    pre_rr, pre_q = filter_rr_intervals(pre_samples)
    pre_metrics = calculate_hrv_metrics(
        pre_rr, quality=pre_q,
        filename=filepath.name, device_name=info.name,
        player_name=info.player_name or filepath.stem,
        window_label="PRE", window_start_s=pre_win[0], window_end_s=pre_win[1],
    )

    # 3. Calcular POST
    post_samples = extract_window_samples(samples, post_win[0], post_win[1])
    post_rr, post_q = filter_rr_intervals(post_samples)
    post_metrics = calculate_hrv_metrics(
        post_rr, quality=post_q,
        filename=filepath.name, device_name=info.name,
        player_name=info.player_name or filepath.stem,
        window_label="POST", window_start_s=post_win[0], window_end_s=post_win[1],
    )

    # 4. Comparación y diferencias
    comp = SessionComparison(
        filename=filepath.name,
        subject_id=info.player_name or filepath.stem,
        device_name=info.name,
        total_duration_s=total_dur_s,
        pre_window=pre_win,
        post_window=post_win,
        t_rise_detected=t_rise_det,
        t_drop_detected=t_drop_det,
        pre_metrics=pre_metrics,
        post_metrics=post_metrics,
        pre_quality=pre_q,
        post_quality=post_q,
    )

    for attr, _ in DIFF_KEYS:
        v_pre = getattr(pre_metrics, attr)
        v_post = getattr(post_metrics, attr)
        if math.isnan(v_pre) or math.isnan(v_post):
            comp.diffs[attr] = (float("nan"), float("nan"))
        else:
            d = v_post - v_pre
            pct = (d / v_pre * 100.0) if v_pre != 0 else float("nan")
            comp.diffs[attr] = (d, pct)

    for w in pre_q.warnings:
        comp.warnings.append(f"PRE: {w}")
    for w in post_q.warnings:
        comp.warnings.append(f"POST: {w}")

    # Mostrar resumen en consola
    print(f"\n  {'Métrica':<14} {'PRE (3 min)':>13} {'POST (3 min)':>13} {'POST - PRE':>13} {'Cambio %':>10}")
    print(f"  {'─' * 67}")
    for attr, label in [
        ("hr_avg", "HR avg (bpm)"),
        ("hr_min", "HR min (bpm)"),
        ("hr_max", "HR max (bpm)"),
        ("av_rr", "AvRR (ms)"),
        ("sdnn", "SDNN (ms)"),
        ("rmssd", "RMSSD (ms)"),
        ("sdsd", "SDSD (ms)"),
        ("std_hr", "STD HR (bpm)"),
        ("pnn50", "pNN50 (%)"),
        ("pnn20", "pNN20 (%)"),
        ("sd1", "SD1 (ms)"),
        ("sd2", "SD2 (ms)"),
        ("ss", "SS"),
        ("r_s_ps", "R-S|Ps"),
        ("ln_rmssd", "Ln(RMSSD)"),
        ("lf_power", "LF Power"),
        ("hf_power", "HF Power"),
        ("lf_hf", "LF/HF"),
    ]:
        vp = getattr(pre_metrics, attr)
        vo = getattr(post_metrics, attr)
        d, pct = comp.diffs[attr]
        print(f"  {label:<14} {vp:>13.2f} {vo:>13.2f} {d:>+13.2f} {pct:>+9.1f}%")

    # 5. Guardar gráfico
    out_dir = output_dir or filepath.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    plot_file = out_dir / f"{filepath.stem}_verificacion_PRE_POST.png"
    if generate_plot and HAS_MATPLOTLIB:
        buf_int = int(round(buffer_s))
        plot_session_segmentation(
            times_s, hrs, pre_win, post_win, pre_metrics, post_metrics, plot_file,
            t_rise=t_rise_det, t_drop=t_drop_det,
            title=f"Sesión: {filepath.stem} | {info.name} (PRE -{buf_int}s / POST +{buf_int}s)",
            buffer_s=buffer_s,
        )
        comp.plot_path = plot_file
        print(f"  ✔ Gráfica generada: {plot_file.name}")

    return comp


# ═══════════════════════════════════════════════════
# Exportación Excel (4 hojas estilo SPRO) y CSV
# ═══════════════════════════════════════════════════

def _r(val: float, dec: int = 2) -> Optional[float]:
    if val is None or (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
        return None
    return round(float(val), dec)


def _fmt(val: float, dec: int = 2) -> str:
    r = _r(val, dec)
    return "" if r is None else f"{r:.{dec}f}"


SPRO_HEADERS = [
    "Archivo", "Dispositivo", "Fase", "Ventana",
    "Duration", "HR max", "HR min", "HR avg",
    "Normal %", "Unknow %", "PVC %",
    "AvRR(ms)", "SDNN(ms)", "RMSSD(ms)", "SDSD(ms)", "STD HR (bpm)",
    "pNN50 %", "pNN20 %",
    "SD1 (ms)", "SD2 (ms)", "SS", "R-S|Ps", "Ln (RMSSD)",
    "VLF Peak", "LF Peak", "HF Peak",
    "VLF Power", "LF Power", "HF Power", "LF/HF",
]


def _spro_row(c: SessionComparison, phase: str) -> List:
    m = c.pre_metrics if phase == "PRE" else c.post_metrics
    win = c.pre_window if phase == "PRE" else c.post_window
    m = m or HRVMetrics()
    return [
        c.filename,
        c.device_name,
        phase,
        f"{fmt_min_sec(win[0])} - {fmt_min_sec(win[1])}",
        fmt_hms(m.duration_s),
        _r(m.hr_max, 2),
        _r(m.hr_min, 2),
        _r(m.hr_avg, 2),
        _r(m.normal_pct, 2),
        _r(m.unknow_pct, 2),
        _r(m.pvc_pct, 2),
        _r(m.av_rr, 2),
        _r(m.sdnn, 2),
        _r(m.rmssd, 2),
        _r(m.sdsd, 2),
        _r(m.std_hr, 2),
        _r(m.pnn50, 2),
        _r(m.pnn20, 2),
        _r(m.sd1, 2),
        _r(m.sd2, 2),
        _r(m.ss, 2),
        _r(m.r_s_ps, 2),
        _r(m.ln_rmssd, 2),
        _r(m.vlf_peak, 5),
        _r(m.lf_peak, 5),
        _r(m.hf_peak, 5),
        _r(m.vlf_power, 1),
        _r(m.lf_power, 1),
        _r(m.hf_power, 1),
        _r(m.lf_hf, 4),
    ]


def export_session_comparisons_xlsx(
    comparisons: List[SessionComparison],
    output_path: Path,
    buffer_s: float = SAFETY_BUFFER_S,
) -> None:
    """Genera Excel profesional con 4 hojas: Tabla SPRO, Comparativa, Diferencias e Incidencias."""
    if not HAS_OPENPYXL:
        return

    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()

    header_font = Font(bold=True, size=10, color="FFFFFF")
    header_fill = PatternFill(start_color="2B4C7E", end_color="2B4C7E", fill_type="solid")
    pre_fill = PatternFill(start_color="EBF5EB", end_color="EBF5EB", fill_type="solid")
    post_fill = PatternFill(start_color="EBF2FA", end_color="EBF2FA", fill_type="solid")
    warn_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    def _style_header(ws, headers: List[str]) -> None:
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "D2"

    def _auto_width(ws, headers: List[str]) -> None:
        for col, h in enumerate(headers, 1):
            ws.column_dimensions[get_column_letter(col)].width = max(len(h) + 3, 11)
        ws.column_dimensions["A"].width = 34

    # ── Hoja 1: Tabla SPRO (PRE y POST, idéntica a SPRO HRV 2) ──
    ws1 = wb.active
    ws1.title = "Tabla SPRO (PRE y POST)"
    _style_header(ws1, SPRO_HEADERS)

    row_i = 2
    for c in comparisons:
        for phase, fill in [("PRE", pre_fill), ("POST", post_fill)]:
            row_vals = _spro_row(c, phase)
            for col, v in enumerate(row_vals, 1):
                cell = ws1.cell(row=row_i, column=col, value=v)
                cell.fill = fill
            row_i += 1
    _auto_width(ws1, SPRO_HEADERS)

    # ── Hoja 2: Comparativa PRE vs POST (resumen ancho 1 fila por sujeto) ──
    ws2 = wb.create_sheet("Comparativa PRE vs POST")
    comp_headers = [
        "Archivo", "Dispositivo", "Ventana PRE", "Ventana POST",
        "PRE HR avg", "POST HR avg", "Δ HR avg", "% HR avg",
        "PRE AvRR", "POST AvRR", "Δ AvRR", "% AvRR",
        "PRE SDNN", "POST SDNN", "Δ SDNN", "% SDNN",
        "PRE RMSSD", "POST RMSSD", "Δ RMSSD", "% RMSSD",
        "PRE Ln(RMSSD)", "POST Ln(RMSSD)", "Δ Ln(RMSSD)", "% Ln(RMSSD)",
        "PRE SDSD", "POST SDSD", "PRE STD HR", "POST STD HR",
        "PRE pNN50%", "POST pNN50%", "PRE pNN20%", "POST pNN20%",
        "PRE SD1", "POST SD1", "PRE SD2", "POST SD2",
        "PRE SS", "POST SS", "Δ SS", "% SS",
        "PRE R-S|Ps", "POST R-S|Ps", "Δ R-S|Ps", "% R-S|Ps",
        "PRE LF Power", "POST LF Power", "PRE HF Power", "POST HF Power",
        "PRE LF/HF", "POST LF/HF", "Δ LF/HF", "% LF/HF",
    ]
    _style_header(ws2, comp_headers)

    for r_idx, c in enumerate(comparisons, 2):
        p = c.pre_metrics or HRVMetrics()
        o = c.post_metrics or HRVMetrics()

        def _dp(k: str, dec: int = 2):
            d, pct = c.diffs.get(k, (float("nan"), float("nan")))
            return _r(d, dec), _r(pct, 1)

        d_hr, p_hr = _dp("hr_avg", 2)
        d_rr, p_rr = _dp("av_rr", 2)
        d_sdnn, p_sdnn = _dp("sdnn", 2)
        d_rmssd, p_rmssd = _dp("rmssd", 2)
        d_ln, p_ln = _dp("ln_rmssd", 2)
        d_ss, p_ss = _dp("ss", 2)
        d_rsps, p_rsps = _dp("r_s_ps", 2)
        d_lfhf, p_lfhf = _dp("lf_hf", 3)

        row_vals = [
            c.filename, c.device_name,
            f"{fmt_min_sec(c.pre_window[0])}-{fmt_min_sec(c.pre_window[1])}",
            f"{fmt_min_sec(c.post_window[0])}-{fmt_min_sec(c.post_window[1])}",
            _r(p.hr_avg), _r(o.hr_avg), d_hr, p_hr,
            _r(p.av_rr), _r(o.av_rr), d_rr, p_rr,
            _r(p.sdnn), _r(o.sdnn), d_sdnn, p_sdnn,
            _r(p.rmssd), _r(o.rmssd), d_rmssd, p_rmssd,
            _r(p.ln_rmssd), _r(o.ln_rmssd), d_ln, p_ln,
            _r(p.sdsd), _r(o.sdsd), _r(p.std_hr), _r(o.std_hr),
            _r(p.pnn50), _r(o.pnn50), _r(p.pnn20), _r(o.pnn20),
            _r(p.sd1), _r(o.sd1), _r(p.sd2), _r(o.sd2),
            _r(p.ss), _r(o.ss), d_ss, p_ss,
            _r(p.r_s_ps), _r(o.r_s_ps), d_rsps, p_rsps,
            _r(p.lf_power, 1), _r(o.lf_power, 1), _r(p.hf_power, 1), _r(o.hf_power, 1),
            _r(p.lf_hf, 4), _r(o.lf_hf, 4), d_lfhf, p_lfhf,
        ]
        for col, v in enumerate(row_vals, 1):
            ws2.cell(row=r_idx, column=col, value=v)
    _auto_width(ws2, comp_headers)

    # ── Hoja 3: Diferencias completas (POST - PRE y %) ──
    ws3 = wb.create_sheet("Diferencias (POST - PRE)")
    diff_headers = ["Archivo", "Dispositivo"]
    for _, lbl in DIFF_KEYS:
        diff_headers.append(f"Δ {lbl}")
        diff_headers.append(f"% {lbl}")
    _style_header(ws3, diff_headers)

    for r_idx, c in enumerate(comparisons, 2):
        row_vals: List = [c.filename, c.device_name]
        for k, _ in DIFF_KEYS:
            d, pct = c.diffs.get(k, (float("nan"), float("nan")))
            row_vals.append(_r(d, 2))
            row_vals.append(_r(pct, 1))
        for col, v in enumerate(row_vals, 1):
            ws3.cell(row=r_idx, column=col, value=v)
    _auto_width(ws3, diff_headers)

    # ── Hoja 4: Calidad e Incidencias ──
    ws4 = wb.create_sheet("Calidad e Incidencias")
    buf_int = int(round(buffer_s))
    q_headers = [
        "Archivo", "Dispositivo", "Duración Sesión (min)",
        "Subida PRE detectada", f"Ventana PRE (-{buf_int}s)", "PRE Normal %", "PRE PVC %", "PRE RR válidos",
        "Bajada POST detectada", f"Ventana POST (+{buf_int}s)", "POST Normal %", "POST PVC %", "POST RR válidos",
        "Incidencias",
    ]
    _style_header(ws4, q_headers)

    for r_idx, c in enumerate(comparisons, 2):
        pq = c.pre_quality or QualityReport()
        oq = c.post_quality or QualityReport()
        row_vals = [
            c.filename, c.device_name, _r(c.total_duration_s / 60.0, 1),
            fmt_min_sec(c.t_rise_detected),
            f"{fmt_min_sec(c.pre_window[0])}-{fmt_min_sec(c.pre_window[1])}",
            _r(pq.normal_pct, 1), _r(pq.pvc_pct, 1), pq.clean_rr_count,
            fmt_min_sec(c.t_drop_detected),
            f"{fmt_min_sec(c.post_window[0])}-{fmt_min_sec(c.post_window[1])}",
            _r(oq.normal_pct, 1), _r(oq.pvc_pct, 1), oq.clean_rr_count,
            " | ".join(c.warnings) if c.warnings else "OK",
        ]
        for col, v in enumerate(row_vals, 1):
            cell = ws4.cell(row=r_idx, column=col, value=v)
            if c.warnings and col == len(row_vals):
                cell.fill = warn_fill
    _auto_width(ws4, q_headers)
    ws4.column_dimensions["N"].width = 45

    try:
        wb.save(output_path)
        print(f"✔ Excel consolidado generado: {output_path}")
    except PermissionError:
        alt = output_path.with_name(f"{output_path.stem}_nuevo.xlsx")
        wb.save(alt)
        print(f"⚠ El archivo Excel original estaba abierto. Guardado en: {alt}")


def export_session_comparisons_csv(
    comparisons: List[SessionComparison], output_path: Path
) -> None:
    """Exporta la tabla SPRO completa (PRE y POST) en formato CSV compatible con Excel español."""
    with open(output_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow(SPRO_HEADERS)
        for c in comparisons:
            for phase in ("PRE", "POST"):
                row = _spro_row(c, phase)
                writer.writerow(["" if v is None else v for v in row])
    print(f"✔ CSV formato SPRO generado: {output_path}")


# ═══════════════════════════════════════════════════
# Comandos CLI
# ═══════════════════════════════════════════════════

def cmd_session(args: argparse.Namespace) -> None:
    filepath = Path(args.file).resolve()
    if not filepath.is_file():
        print(f"ERROR: No se encuentra: {filepath}", file=sys.stderr)
        sys.exit(1)

    pre_s = parse_time_to_seconds(args.pre_start)
    post_s = parse_time_to_seconds(args.post_start)
    out_dir = Path(args.output) if args.output else filepath.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    buffer_s = float(getattr(args, "buffer", SAFETY_BUFFER_S))

    comp = process_session_file(
        filepath, pre_start_s=pre_s, post_start_s=post_s,
        output_dir=out_dir, generate_plot=not args.no_plot,
        buffer_s=buffer_s,
    )

    stem = filepath.stem
    export_session_comparisons_csv([comp], out_dir / f"{stem}_resumen_PRE_POST.csv")
    if HAS_OPENPYXL:
        export_session_comparisons_xlsx(
            [comp], out_dir / f"{stem}_resumen_PRE_POST.xlsx", buffer_s=buffer_s
        )


def cmd_batch_sessions(args: argparse.Namespace) -> None:
    input_dir = Path(args.folder).resolve()
    if not input_dir.is_dir():
        print(f"ERROR: No se encuentra la carpeta: {input_dir}", file=sys.stderr)
        sys.exit(1)

    out_dir = Path(args.output) if args.output else input_dir / "resultados_hrv"
    out_dir.mkdir(parents=True, exist_ok=True)
    buffer_s = float(getattr(args, "buffer", SAFETY_BUFFER_S))
    recursive = bool(getattr(args, "recursive", False))

    qul_files = sorted(input_dir.rglob("*.qul") if recursive else input_dir.glob("*.qul"))
    if not qul_files:
        print(f"No se encontraron archivos .qul en: {input_dir}")
        sys.exit(1)

    buf_int = int(round(buffer_s))
    print(f"\n{'=' * 72}")
    print(f"  PROCESAMIENTO POR LOTES: SESIONES COMPLETAS (PRE -{buf_int}s / POST +{buf_int}s)")
    print(f"{'=' * 72}")
    print(f"  Carpeta entrada : {input_dir}")
    print(f"  Archivos .qul   : {len(qul_files)}")
    print(f"  Carpeta salida  : {out_dir}")

    comparisons: List[SessionComparison] = []
    for qf in qul_files:
        try:
            comp = process_session_file(
                qf, output_dir=out_dir, generate_plot=not args.no_plot, buffer_s=buffer_s
            )
            comparisons.append(comp)
        except Exception as e:
            print(f"\n  ✘ Error en {qf.name}: {e}")

    if comparisons:
        print(f"\n{'═' * 72}")
        print(f"  EXPORTANDO RESULTADOS GLOBALES (FORMATO SPRO + COMPARATIVA)")
        print(f"{'═' * 72}")
        export_session_comparisons_csv(comparisons, out_dir / "tabla_comparativa_PRE_POST.csv")
        if HAS_OPENPYXL:
            export_session_comparisons_xlsx(
                comparisons, out_dir / "tabla_comparativa_PRE_POST.xlsx", buffer_s=buffer_s
            )

    print(f"\n✔ Proceso finalizado. Sesiones procesadas: {len(comparisons)} de {len(qul_files)}")
    print(f"  Resultados guardados en: {out_dir}")


def cmd_single(args: argparse.Namespace) -> None:
    filepath = Path(args.file).resolve()
    data = filepath.read_bytes()
    info, sensors, bstart = parse_xml_header(data)
    hrm_code = find_hrm_channel_code(sensors)
    records = parse_binary_records(data, bstart, {hrm_code})
    samples = extract_hrm_samples(records, hrm_code)
    clean_rr, q = filter_rr_intervals(samples)
    m = calculate_hrv_metrics(
        clean_rr, quality=q, filename=filepath.name,
        device_name=info.name, player_name=info.player_name, window_label="FULL",
    )
    print(f"\nMétricas SPRO para {filepath.name}:")
    print(f"  HR avg: {m.hr_avg:.2f} (min {m.hr_min:.2f}, max {m.hr_max:.2f}, STD {m.std_hr:.2f})")
    print(f"  AvRR: {m.av_rr:.2f} ms | SDNN: {m.sdnn:.2f} | RMSSD: {m.rmssd:.2f} | SDSD: {m.sdsd:.2f}")
    print(f"  pNN50: {m.pnn50:.2f}% | pNN20: {m.pnn20:.2f}% | Ln(RMSSD): {m.ln_rmssd:.2f}")
    print(f"  SD1: {m.sd1:.2f} | SD2: {m.sd2:.2f} | SS: {m.ss:.2f} | R-S|Ps: {m.r_s_ps:.2f}")
    print(f"  VLF: {m.vlf_power:.1f} (@{m.vlf_peak:.5f} Hz) | LF: {m.lf_power:.1f} (@{m.lf_peak:.5f} Hz) | HF: {m.hf_power:.1f} (@{m.hf_peak:.5f} Hz) | LF/HF: {m.lf_hf:.4f}")


# ═══════════════════════════════════════════════════
# Selectores interactivos portables (GUI + fallback consola)
# ═══════════════════════════════════════════════════

def _clean_path_input(raw: str) -> str:
    """Limpia espacios y comillas simples/dobles al arrastrar y soltar rutas."""
    return raw.strip().strip('"').strip("'").strip()


def _select_folder(
    title: str,
    fallback_prompt: str,
    allow_empty_default: Optional[Path] = None,
) -> Optional[Path]:
    """
    Abre un selector gráfico de carpeta si hay TTY y tkinter está disponible.
    Si no hay GUI o se cancela, permite escribir/arrastrar la ruta por consola.
    """
    selected: Optional[str] = None
    if sys.stdin.isatty():
        try:
            import tkinter as tk
            from tkinter import filedialog

            root = tk.Tk()
            try:
                root.withdraw()
                root.attributes("-topmost", True)
                root.update()
                selected = filedialog.askdirectory(title=title, mustexist=False)
            finally:
                root.destroy()
        except Exception:
            selected = None

    if selected:
        return Path(selected).resolve()

    if sys.stdin.isatty() and selected == "":
        print("  (No se seleccionó carpeta en la ventana. Puedes pegarla/arrastrarla o pulsar Enter para cancelar/usar defecto.)")

    raw = _clean_path_input(input(f"  {fallback_prompt}"))
    if not raw:
        return allow_empty_default.resolve() if allow_empty_default is not None else None
    return Path(raw).resolve()


def _select_file(title: str, fallback_prompt: str) -> Optional[Path]:
    """
    Abre un selector gráfico de archivo .qul si hay TTY y tkinter está disponible.
    Si no hay GUI o se cancela, permite escribir/arrastrar la ruta por consola.
    """
    selected: Optional[str] = None
    if sys.stdin.isatty():
        try:
            import tkinter as tk
            from tkinter import filedialog

            root = tk.Tk()
            try:
                root.withdraw()
                root.attributes("-topmost", True)
                root.update()
                selected = filedialog.askopenfilename(
                    title=title,
                    filetypes=[("Archivos WIMU (.qul)", "*.qul"), ("Todos los archivos", "*.*")],
                )
            finally:
                root.destroy()
        except Exception:
            selected = None

    if selected:
        return Path(selected).resolve()

    if sys.stdin.isatty() and selected == "":
        print("  (No se seleccionó archivo en la ventana. Puedes pegarlo/arrastrarlo o pulsar Enter para cancelar.)")

    raw = _clean_path_input(input(f"  {fallback_prompt}"))
    if not raw:
        return None
    return Path(raw).resolve()


def cmd_menu(args: argparse.Namespace) -> None:
    """Menú interactivo 100% portable: pregunta siempre qué carpeta/archivo analizar y dónde guardar."""
    current_buffer = float(getattr(args, "buffer", SAFETY_BUFFER_S))

    while True:
        buf_int = int(round(current_buffer))
        print("\n" + "=" * 72)
        print(f"   ANALIZADOR HRV (.qul / WIMU) - Formato SPRO (PRE -{buf_int}s / POST +{buf_int}s)")
        print("=" * 72)
        print("  [1] Analizar una carpeta de sesiones (.qul)")
        print("  [2] Analizar un archivo .qul individual (automático o minutos manuales)")
        print(f"  [3] Cambiar margen de seguridad (actual: {buf_int} s)")
        print("  [0] Salir")
        print("=" * 72)

        try:
            choice = input("  Elige una opción: ").strip()
        except EOFError:
            break

        if choice == "0":
            break

        if choice == "1":
            print("\n  Paso 1: Selecciona la carpeta que contiene los archivos .qul.")
            in_dir = _select_folder(
                "Selecciona la carpeta con los archivos .qul a analizar",
                "Ruta de la carpeta con archivos .qul: ",
            )
            if in_dir is None:
                print("  Operación cancelada.")
                continue
            if not in_dir.is_dir():
                print(f"  ERROR: No existe la carpeta: {in_dir}")
                input("\n  Pulsa Enter para volver al menú...")
                continue

            top_files = list(in_dir.glob("*.qul"))
            recursive = False
            if not top_files:
                sub_files = list(in_dir.rglob("*.qul"))
                if not sub_files:
                    print(f"  No se encontraron archivos .qul en: {in_dir}")
                    input("\n  Pulsa Enter para volver al menú...")
                    continue
                ans = input(
                    f"  No hay .qul en la raíz, pero se encontraron {len(sub_files)} en subcarpetas. "
                    "¿Analizar todas las subcarpetas? (s/n): "
                ).strip().lower()
                if ans not in ("s", "si", "sí", "y", "yes"):
                    print("  Operación cancelada.")
                    continue
                recursive = True

            default_out = in_dir / "resultados_hrv"
            print("\n  Paso 2: Selecciona la carpeta donde guardar Excel, CSV y gráficas.")
            out_dir = _select_folder(
                "Selecciona la carpeta donde guardar los resultados (Excel, CSV y graficas)",
                "Carpeta de salida (Enter para crear 'resultados_hrv' dentro de la carpeta elegida): ",
                allow_empty_default=default_out,
            )
            if out_dir is None:
                out_dir = default_out

            ns = argparse.Namespace(
                folder=str(in_dir),
                output=str(out_dir),
                no_plot=False,
                buffer=current_buffer,
                recursive=recursive,
            )
            try:
                cmd_batch_sessions(ns)
            except SystemExit:
                pass
            input("\n  Pulsa Enter para volver al menú...")
            continue

        if choice == "2":
            print("\n  Paso 1: Selecciona el archivo .qul a analizar.")
            file_path = _select_file(
                "Selecciona el archivo .qul a analizar",
                "Ruta del archivo .qul: ",
            )
            if file_path is None:
                print("  Operación cancelada.")
                continue
            if not file_path.is_file():
                print(f"  ERROR: No existe el archivo: {file_path}")
                input("\n  Pulsa Enter para volver al menú...")
                continue

            print("\n  Paso 2: Selecciona la carpeta donde guardar Excel, CSV y gráfica.")
            out_dir = _select_folder(
                "Selecciona la carpeta donde guardar los resultados (Excel, CSV y grafica)",
                "Carpeta de salida (Enter para guardar junto al archivo .qul): ",
                allow_empty_default=file_path.parent,
            )
            if out_dir is None:
                out_dir = file_path.parent

            pre_m = input(
                f"  Inicio manual PRE en MM:SS (Enter para automático -{buf_int}s subida): "
            ).strip() or None
            post_m = input(
                f"  Inicio manual POST en MM:SS (Enter para automático +{buf_int}s bajada): "
            ).strip() or None

            ns = argparse.Namespace(
                file=str(file_path),
                pre_start=pre_m,
                post_start=post_m,
                output=str(out_dir),
                no_plot=False,
                buffer=current_buffer,
            )
            try:
                cmd_session(ns)
            except SystemExit:
                pass
            input("\n  Pulsa Enter para volver al menú...")
            continue

        if choice == "3":
            raw_buf = input(
                f"\n  Nuevo margen de seguridad en segundos (0-60, actual {buf_int}): "
            ).strip()
            if raw_buf:
                try:
                    val = float(raw_buf.replace(",", "."))
                    if 0.0 <= val <= 60.0:
                        current_buffer = val
                        print(f"  ✔ Margen actualizado a {int(round(current_buffer))} s.")
                    else:
                        print("  ⚠ El margen debe estar entre 0 y 60 segundos.")
                except ValueError:
                    print("  ⚠ Valor no válido.")
            continue

        print("  Opción no válida.")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Analizador HRV completo estilo SPRO desde archivos .qul (WIMU)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    subparsers = parser.add_subparsers(dest="command", required=False)

    sp_menu = subparsers.add_parser("menu", help="Menú interactivo con selección de carpetas")
    sp_menu.add_argument(
        "--buffer", type=float, default=SAFETY_BUFFER_S,
        help=f"Margen de seguridad inicial en segundos (default: {int(SAFETY_BUFFER_S)})",
    )

    sp_sess = subparsers.add_parser(
        "session",
        help=f"Analizar un archivo .qul de sesión completa (PRE -{int(SAFETY_BUFFER_S)}s / POST +{int(SAFETY_BUFFER_S)}s)",
    )
    sp_sess.add_argument("file", help="Ruta al archivo .qul continuo")
    sp_sess.add_argument("--pre-start", default=None, help="Inicio manual de PRE (ej: '7:15')")
    sp_sess.add_argument("--post-start", default=None, help="Inicio manual de POST (ej: '70:40')")
    sp_sess.add_argument("--output", "-o", default=None, help="Directorio de salida")
    sp_sess.add_argument("--no-plot", action="store_true", help="No generar gráfica PNG")
    sp_sess.add_argument(
        "--buffer", type=float, default=SAFETY_BUFFER_S,
        help=f"Margen de seguridad en segundos (default: {int(SAFETY_BUFFER_S)})",
    )

    sp_bsess = subparsers.add_parser("batch-sessions", help="Procesar carpeta con sesiones continuas")
    sp_bsess.add_argument("folder", help="Carpeta con archivos .qul")
    sp_bsess.add_argument("--output", "-o", default=None, help="Directorio de salida")
    sp_bsess.add_argument("--no-plot", action="store_true", help="No generar gráficas PNG")
    sp_bsess.add_argument("--recursive", "-r", action="store_true", help="Buscar .qul también en subcarpetas")
    sp_bsess.add_argument(
        "--buffer", type=float, default=SAFETY_BUFFER_S,
        help=f"Margen de seguridad en segundos (default: {int(SAFETY_BUFFER_S)})",
    )

    sp_single = subparsers.add_parser("single", help="Procesar un archivo completo sin segmentar")
    sp_single.add_argument("file", help="Ruta al archivo .qul")

    args = parser.parse_args()
    if args.command is None or args.command == "menu":
        cmd_menu(args)
    elif args.command == "session":
        cmd_session(args)
    elif args.command == "batch-sessions":
        cmd_batch_sessions(args)
    elif args.command == "single":
        cmd_single(args)


if __name__ == "__main__":
    main()
