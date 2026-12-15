#!/usr/bin/env python3
"""Simulasi Fisika Terapan: dua kasus rotasi dan dua kasus mekanika fluida.

Semua parameter dasar dapat diubah pada bagian PARAMETER di bawah.
Skrip membuat tabel CSV, grafik PNG, dan ringkasan JSON.

Catatan: ini simulasi berbasis model, bukan rekaman pengukuran laboratorium.
"""
from __future__ import annotations

import csv
import json
import math
from pathlib import Path

import numpy as np
import matplotlib
matplotlib.use("Agg")  # memastikan ekspor grafik berjalan tanpa GUI
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "hasil"
PLOTS = OUT / "grafik"
TABLES = OUT / "tabel"
for folder in (OUT, PLOTS, TABLES):
    folder.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# PARAMETER DASAR (SI)
# ---------------------------------------------------------------------------
g = 9.80665

# Rotasi K1: Spiderwheel berdasar Mears (2015)
MEARS = {
    "M_total_kg": 7.47,
    "m_slider_kg": 0.67349,
    "n_slider": 8,
    "m_hub_kg": 2.081,
    "r_hub_m": 0.0455,
    "r_axle_m": 0.0250,   # asumsi rancangan; Mears tidak melaporkan radius ini secara eksplisit
    "r_slider_m": [0.076, 0.106, 0.136, 0.166, 0.196, 0.226, 0.256, 0.286, 0.306],
    "run_m": 1.050,
    "drop_m": 0.300,
    "mu_s_assumed": 0.40,
}

# Rotasi K2: piringan + massa gantung + rugi poros
DISK = {
    "M_disk_kg": 1.00,
    "R_disk_m": 0.100,
    "r_drum_m": 0.020,
    "m_hang_kg": 0.100,
    "drop_m": 0.800,
    "tau_coulomb_Nm": 0.0010,
    "b_viscous_Nms": 0.0002,
}

# Fluida K1: pengurasan tangki silinder, outlet tajam
TANK = {
    "D_tank_m": 1.00,
    "d_orifice_m": 0.050,
    "h0_m": 2.00,
    "Cd": 0.62,
    "rho_water_kgm3": 998.2,
}

# Fluida K2: falling-ball viscometer, gliserol murni pada 20 C
BALL = {
    "rho_fluid_kgm3": 1260.0,
    "mu_reference_Pas": 1.490,
    "rho_ball_kgm3": 7850.0,
    "d_ball_m": 0.0020,
    "D_tube_m": 0.050,
    "timing_length_m": 0.200,
    "temperature_C": 20.0,
}


def write_csv(path: Path, rows: list[dict]) -> None:
    if not rows:
        return
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def savefig(name: str) -> None:
    plt.tight_layout()
    plt.savefig(PLOTS / name, dpi=180, bbox_inches="tight")
    plt.close()


def rk4_scalar(fun, y0: float, t0: float, t1: float, steps: int) -> float:
    """RK4 skalar untuk pemeriksaan independen terhadap solusi tertutup."""
    dt = (t1 - t0) / steps
    y = float(y0)
    t = float(t0)
    for _ in range(steps):
        k1 = fun(t, y)
        k2 = fun(t + 0.5 * dt, y + 0.5 * dt * k1)
        k3 = fun(t + 0.5 * dt, y + 0.5 * dt * k2)
        k4 = fun(t + dt, y + dt * k3)
        y += dt * (k1 + 2*k2 + 2*k3 + k4) / 6.0
        t += dt
    return y


def rk4_pair(fun, y0: tuple[float, float], t0: float, t1: float, steps: int) -> tuple[float, float]:
    """RK4 dua keadaan (posisi dan kecepatan sudut)."""
    dt = (t1 - t0) / steps
    y = np.array(y0, dtype=float)
    t = float(t0)
    for _ in range(steps):
        k1 = np.asarray(fun(t, y), dtype=float)
        k2 = np.asarray(fun(t + 0.5*dt, y + 0.5*dt*k1), dtype=float)
        k3 = np.asarray(fun(t + 0.5*dt, y + 0.5*dt*k2), dtype=float)
        k4 = np.asarray(fun(t + dt, y + dt*k3), dtype=float)
        y += dt * (k1 + 2*k2 + 2*k3 + k4) / 6.0
        t += dt
    return float(y[0]), float(y[1])


# ---------------------------------------------------------------------------
# KASUS ROTASI 1: SPIDERWHEEL (MODEL MASSA TITIK + HUB SILINDER)
# ---------------------------------------------------------------------------
def mears_case(r_slider: float) -> dict:
    M = MEARS["M_total_kg"]
    mg = MEARS["m_slider_kg"]
    n = MEARS["n_slider"]
    mh = MEARS["m_hub_kg"]
    rh = MEARS["r_hub_m"]
    R = MEARS["r_axle_m"]
    L = MEARS["run_m"]
    dh = MEARS["drop_m"]
    theta = math.asin(dh / L)
    I = n * mg * r_slider**2 + 0.5 * mh * rh**2
    a = g * math.sin(theta) / (1.0 + I / (M * R**2))
    v = math.sqrt(2.0 * a * L)
    t = math.sqrt(2.0 * L / a)
    alpha = a / R
    friction = I * a / R**2
    mu_min = I / (M * R**2 + I) * math.tan(theta)
    E_p = M * g * dh
    E_k = 0.5 * M * v**2 + 0.5 * I * (v / R)**2
    return {
        "r_slider_m": r_slider,
        "I_model_kgm2": I,
        "theta_deg": math.degrees(theta),
        "a_m_s2": a,
        "alpha_rad_s2": alpha,
        "v_end_m_s": v,
        "t_run_s": t,
        "friction_N": friction,
        "mu_s_min": mu_min,
        "mu_s_assumed": MEARS["mu_s_assumed"],
        "no_slip_margin": MEARS["mu_s_assumed"] / mu_min,
        "energy_residual_J": E_p - E_k,
    }


def run_rotation_case_1() -> tuple[dict, list[dict]]:
    rows = [mears_case(r) for r in MEARS["r_slider_m"]]
    baseline = mears_case(0.196)
    write_csv(TABLES / "rotasi_kasus1_spiderwheel.csv", rows)

    r = np.array([x["r_slider_m"] for x in rows])
    I = np.array([x["I_model_kgm2"] for x in rows])
    v = np.array([x["v_end_m_s"] for x in rows])
    mu = np.array([x["mu_s_min"] for x in rows])

    plt.figure(figsize=(7.2, 4.4))
    plt.plot(r, I, marker="o")
    plt.xlabel("Jari-jari posisi massa geser, r (m)")
    plt.ylabel("Momen inersia model, I (kg m²)")
    plt.title("Spiderwheel: momen inersia terhadap posisi massa")
    plt.grid(True, alpha=0.3)
    savefig("rotasi_k1_I_vs_r.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.plot(r, v, marker="o")
    plt.xlabel("Jari-jari posisi massa geser, r (m)")
    plt.ylabel("Kecepatan akhir, v (m/s)")
    plt.title("Spiderwheel: kecepatan translasi terhadap posisi massa")
    plt.grid(True, alpha=0.3)
    savefig("rotasi_k1_kecepatan_vs_r.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.plot(r, mu, marker="o", label="μs minimum")
    plt.axhline(MEARS["mu_s_assumed"], linestyle="--", label="μs asumsi")
    plt.xlabel("Jari-jari posisi massa geser, r (m)")
    plt.ylabel("Koefisien gesek statis")
    plt.title("Pemeriksaan kondisi menggelinding tanpa selip")
    plt.legend()
    plt.grid(True, alpha=0.3)
    savefig("rotasi_k1_batas_selip.png")
    return baseline, rows


# ---------------------------------------------------------------------------
# KASUS ROTASI 2: MASSA GANTUNG MEMUTAR PIRINGAN
# ---------------------------------------------------------------------------
def disk_fall(M_disk: float, m_hang: float) -> dict:
    I = 0.5 * M_disk * DISK["R_disk_m"]**2
    r = DISK["r_drum_m"]
    tau = DISK["tau_coulomb_Nm"]
    b = DISK["b_viscous_Nms"]
    h = DISK["drop_m"]
    J = I + m_hang * r**2
    drive = m_hang * g * r - tau
    if drive <= 0:
        raise ValueError("Torsi penggerak harus melebihi torsi gesek Coulomb.")
    if b > 0:
        omega_inf = drive / b
        def y_of_t(t: float) -> float:
            return r * omega_inf * (t - J / b * (1.0 - math.exp(-b * t / J)))
        lo, hi = 0.0, 1.0
        while y_of_t(hi) < h:
            hi *= 2.0
        for _ in range(100):
            mid = 0.5 * (lo + hi)
            if y_of_t(mid) < h:
                lo = mid
            else:
                hi = mid
        t_drop = 0.5 * (lo + hi)
        omega = omega_inf * (1.0 - math.exp(-b * t_drop / J))
        alpha_end = drive / J * math.exp(-b * t_drop / J)
        alpha0 = drive / J
        # Dissipasi viskos dihitung dengan integrasi trapesium dari b*omega(t)^2.
        ts = np.linspace(0.0, t_drop, 20001)
        ws = omega_inf * (1.0 - np.exp(-b * ts / J))
        E_visc = float(np.sum(0.5 * (b * ws[:-1]**2 + b * ws[1:]**2) * np.diff(ts)))
    else:
        alpha0 = drive / J
        t_drop = math.sqrt(2.0 * h / (r * alpha0))
        omega = alpha0 * t_drop
        alpha_end = alpha0
        E_visc = 0.0
    v_end = r * omega
    alpha_avg = 2.0 * h / (r * t_drop**2)
    # Estimasi naif dari percepatan rata-rata, dengan asumsi tidak ada gesekan poros.
    I_est_naive = m_hang * g * r / alpha_avg - m_hang * r**2
    bias = (I_est_naive - I) / I * 100.0
    tension_end = m_hang * (g - alpha_end * r)
    E_grav = m_hang * g * h
    E_kin = 0.5 * m_hang * v_end**2 + 0.5 * I * omega**2
    E_coulomb = tau * h / r
    residual = E_grav - E_kin - E_coulomb - E_visc
    return {
        "M_disk_kg": M_disk,
        "I_true_kgm2": I,
        "m_hang_kg": m_hang,
        "J_kgm2": J,
        "alpha0_rad_s2": alpha0,
        "alpha_end_rad_s2": alpha_end,
        "omega_end_rad_s": omega,
        "v_hang_end_m_s": v_end,
        "t_drop_s": t_drop,
        "tension_end_N": tension_end,
        "I_est_naive_kgm2": I_est_naive,
        "bias_naive_percent": bias,
        "E_gravity_J": E_grav,
        "E_kinetic_J": E_kin,
        "E_coulomb_J": E_coulomb,
        "E_viscous_J": E_visc,
        "energy_residual_J": residual,
    }


def run_rotation_case_2() -> tuple[dict, list[dict]]:
    baseline = disk_fall(DISK["M_disk_kg"], DISK["m_hang_kg"])
    rows = [disk_fall(Md, mh) for Md in [0.5, 1.0, 2.0] for mh in [0.05, 0.10, 0.20, 0.40]]
    write_csv(TABLES / "rotasi_kasus2_bias_gesek.csv", rows)

    # Bias terhadap massa gantung untuk tiga massa piringan.
    plt.figure(figsize=(7.2, 4.4))
    for Md in [0.5, 1.0, 2.0]:
        sub = [x for x in rows if x["M_disk_kg"] == Md]
        plt.plot([x["m_hang_kg"] for x in sub], [x["bias_naive_percent"] for x in sub], marker="o", label=f"M piringan = {Md:g} kg")
    plt.xlabel("Massa gantung (kg)")
    plt.ylabel("Bias estimasi I jika gesekan diabaikan (%)")
    plt.title("Pengaruh massa gantung dan massa piringan terhadap bias")
    plt.legend()
    plt.grid(True, alpha=0.3)
    savefig("rotasi_k2_bias.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.bar(["Energi gravitasi", "Energi kinetik", "Kerja gesek Coulomb", "Disipasi viskos"],
            [baseline["E_gravity_J"], baseline["E_kinetic_J"], baseline["E_coulomb_J"], baseline["E_viscous_J"]])
    plt.ylabel("Energi (J)")
    plt.title("Neraca energi sistem piringan dan massa gantung")
    plt.xticks(rotation=15, ha="right")
    plt.grid(True, axis="y", alpha=0.3)
    savefig("rotasi_k2_neraca_energi.png")
    return baseline, rows


# ---------------------------------------------------------------------------
# FLUIDA KASUS 1: TANGKI SILINDER DIKURAS
# ---------------------------------------------------------------------------
def tank_solution(D_tank: float, d_orifice: float, h0: float | None = None) -> dict:
    if h0 is None:
        h0 = TANK["h0_m"]
    A = math.pi * D_tank**2 / 4.0
    ao = math.pi * d_orifice**2 / 4.0
    Cd = TANK["Cd"]
    k = Cd * ao / A * math.sqrt(g / 2.0)
    t_empty = math.sqrt(h0) / k
    Q0 = Cd * ao * math.sqrt(2.0 * g * h0)
    return {"D_tank_m": D_tank, "d_orifice_m": d_orifice, "h0_m": h0,
            "A_tank_m2": A, "A_orifice_m2": ao, "Cd": Cd,
            "Q0_m3_s": Q0, "t_empty_s": t_empty, "t_empty_min": t_empty / 60.0,
            "V_initial_m3": A * h0}


def tank_h(t: np.ndarray | float, D_tank: float, d_orifice: float, h0: float | None = None) -> np.ndarray:
    if h0 is None:
        h0 = TANK["h0_m"]
    A = math.pi * D_tank**2 / 4.0
    ao = math.pi * d_orifice**2 / 4.0
    k = TANK["Cd"] * ao / A * math.sqrt(g / 2.0)
    return np.maximum(0.0, np.sqrt(h0) - k * np.asarray(t))**2


def run_tank_case() -> tuple[dict, list[dict]]:
    baseline = tank_solution(TANK["D_tank_m"], TANK["d_orifice_m"])
    rows = [tank_solution(D, TANK["d_orifice_m"]) for D in [0.8, 1.0, 1.2]]
    rows += [tank_solution(TANK["D_tank_m"], d) for d in [0.04, 0.05, 0.06]]
    write_csv(TABLES / "fluida_tangki_sweep.csv", rows)

    ds = [0.04, 0.05, 0.06]
    solutions = [tank_solution(TANK["D_tank_m"], d) for d in ds]
    tmax = max(x["t_empty_s"] for x in solutions)
    t = np.linspace(0.0, tmax, 500)

    plt.figure(figsize=(7.2, 4.4))
    for d in ds:
        plt.plot(t / 60.0, tank_h(t, TANK["D_tank_m"], d), label=f"d outlet = {d*1000:.0f} mm")
    plt.xlabel("Waktu (menit)")
    plt.ylabel("Tinggi muka air, h (m)")
    plt.title("Penurunan muka air untuk tiga diameter outlet")
    plt.legend()
    plt.grid(True, alpha=0.3)
    savefig("fluida_tangki_h_vs_t.png")

    plt.figure(figsize=(7.2, 4.4))
    for d in ds:
        sol = tank_solution(TANK["D_tank_m"], d)
        q = TANK["Cd"] * sol["A_orifice_m2"] * np.sqrt(2.0 * g * tank_h(t, TANK["D_tank_m"], d))
        plt.plot(t / 60.0, q * 1000.0, label=f"d outlet = {d*1000:.0f} mm")
    plt.xlabel("Waktu (menit)")
    plt.ylabel("Debit, Q (L/s)")
    plt.title("Debit keluar selama pengurasan tangki")
    plt.legend()
    plt.grid(True, alpha=0.3)
    savefig("fluida_tangki_Q_vs_t.png")

    plt.figure(figsize=(7.2, 4.4))
    dvals = np.array([0.035, 0.040, 0.045, 0.050, 0.055, 0.060, 0.065])
    times = [tank_solution(TANK["D_tank_m"], d)["t_empty_min"] for d in dvals]
    plt.plot(dvals * 1000.0, times, marker="o")
    plt.xlabel("Diameter outlet (mm)")
    plt.ylabel("Waktu pengosongan (menit)")
    plt.title("Pengaruh diameter outlet terhadap waktu pengosongan")
    plt.grid(True, alpha=0.3)
    savefig("fluida_tangki_tempty_vs_d.png")

    plt.figure(figsize=(7.2, 4.4))
    Dvals = np.array([0.7, 0.8, 0.9, 1.0, 1.1, 1.2, 1.3])
    times = [tank_solution(D, TANK["d_orifice_m"])["t_empty_min"] for D in Dvals]
    plt.plot(Dvals, times, marker="o")
    plt.xlabel("Diameter tangki (m)")
    plt.ylabel("Waktu pengosongan (menit)")
    plt.title("Pengaruh diameter tangki terhadap waktu pengosongan")
    plt.grid(True, alpha=0.3)
    savefig("fluida_tangki_tempty_vs_D.png")
    return baseline, rows


# ---------------------------------------------------------------------------
# FLUIDA KASUS 2: FALLING-BALL VISCOMETER
# ---------------------------------------------------------------------------
def faxen_wall_factor(d_ball: float, D_tube: float) -> float:
    lam = d_ball / D_tube
    return 1.0 - 2.10444 * lam + 2.08877 * lam**3 - 0.94813 * lam**5


def falling_ball(d_ball: float, D_tube: float) -> dict:
    rho_f = BALL["rho_fluid_kgm3"]
    rho_s = BALL["rho_ball_kgm3"]
    mu = BALL["mu_reference_Pas"]
    L = BALL["timing_length_m"]
    Fw = faxen_wall_factor(d_ball, D_tube)
    v_inf = (rho_s - rho_f) * g * d_ball**2 / (18.0 * mu)
    v_measured = Fw * v_inf
    t_fall = L / v_measured
    Re_inf = rho_f * v_inf * d_ball / mu
    Re_meas = rho_f * v_measured * d_ball / mu
    mu_uncorrected = (rho_s - rho_f) * g * d_ball**2 / (18.0 * v_measured)
    mu_corrected = Fw * mu_uncorrected
    return {
        "d_ball_mm": d_ball * 1000.0,
        "D_tube_mm": D_tube * 1000.0,
        "d_over_D": d_ball / D_tube,
        "Faxen_wall_factor": Fw,
        "v_unbounded_m_s": v_inf,
        "v_measured_m_s": v_measured,
        "fall_time_s": t_fall,
        "Re_unbounded": Re_inf,
        "Re_measured": Re_meas,
        "mu_uncorrected_Pas": mu_uncorrected,
        "mu_corrected_Pas": mu_corrected,
        "mu_reference_Pas": mu,
        "error_uncorrected_percent": (mu_uncorrected / mu - 1.0) * 100.0,
        "error_corrected_percent": (mu_corrected / mu - 1.0) * 100.0,
    }


def run_ball_case() -> tuple[dict, list[dict]]:
    baseline = falling_ball(BALL["d_ball_m"], BALL["D_tube_m"])
    rows_d = [falling_ball(d, BALL["D_tube_m"]) for d in [0.0015, 0.0020, 0.0025]]
    rows_D = [falling_ball(BALL["d_ball_m"], D) for D in [0.040, 0.050, 0.060]]
    write_csv(TABLES / "fluida_viskometer_variasi_bola.csv", rows_d)
    write_csv(TABLES / "fluida_viskometer_variasi_tabung.csv", rows_D)

    plt.figure(figsize=(7.2, 4.4))
    plt.plot([x["d_ball_mm"] for x in rows_d], [x["fall_time_s"] for x in rows_d], marker="o")
    plt.xlabel("Diameter bola (mm)")
    plt.ylabel("Waktu tempuh pada jarak 0,20 m (s)")
    plt.title("Pengaruh diameter bola terhadap waktu jatuh")
    plt.grid(True, alpha=0.3)
    savefig("fluida_bola_waktu_vs_d.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.plot([x["D_tube_mm"] for x in rows_D], [x["Faxen_wall_factor"] for x in rows_D], marker="o")
    plt.xlabel("Diameter dalam tabung (mm)")
    plt.ylabel("Faktor koreksi dinding Faxén")
    plt.title("Pengaruh diameter tabung terhadap efek dinding")
    plt.grid(True, alpha=0.3)
    savefig("fluida_bola_faxen_vs_D.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.plot([x["D_tube_mm"] for x in rows_D], [x["mu_uncorrected_Pas"] for x in rows_D], marker="o", label="Tanpa koreksi dinding")
    plt.plot([x["D_tube_mm"] for x in rows_D], [x["mu_corrected_Pas"] for x in rows_D], marker="s", label="Dengan koreksi Faxén")
    plt.axhline(BALL["mu_reference_Pas"], linestyle="--", label="Nilai acuan gliserol")
    plt.xlabel("Diameter dalam tabung (mm)")
    plt.ylabel("Viskositas dinamis hasil estimasi (Pa s)")
    plt.title("Dampak koreksi dinding pada estimasi viskositas")
    plt.legend()
    plt.grid(True, alpha=0.3)
    savefig("fluida_bola_mu_vs_D.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.plot([x["d_ball_mm"] for x in rows_d], [x["Re_unbounded"] for x in rows_d], marker="o")
    plt.xlabel("Diameter bola (mm)")
    plt.ylabel("Bilangan Reynolds partikel")
    plt.title("Pemeriksaan asumsi aliran Stokes")
    plt.grid(True, alpha=0.3)
    savefig("fluida_bola_Re_vs_d.png")
    return baseline, rows_d + rows_D


def main() -> None:
    k1, k1rows = run_rotation_case_1()
    k2, k2rows = run_rotation_case_2()
    tank, tankrows = run_tank_case()
    ball, ballrows = run_ball_case()

    # Verifikasi independen K2: RK4 untuk y dan omega dibanding solusi analitik.
    Md = DISK["M_disk_kg"]
    mh = DISK["m_hang_kg"]
    I_disk = 0.5 * Md * DISK["R_disk_m"]**2
    rr = DISK["r_drum_m"]
    JJ = I_disk + mh * rr**2
    tau = DISK["tau_coulomb_Nm"]
    bb = DISK["b_viscous_Nms"]
    drive = mh * g * rr - tau
    t2 = k2["t_drop_s"]
    def rhs_disk(t, state):
        y, omega = state
        return (rr * omega, (drive - bb * omega) / JJ)
    y_rk4, omega_rk4 = rk4_pair(rhs_disk, (0.0, 0.0), 0.0, t2, 20000)
    k2_position_relerr = abs(y_rk4 - DISK["drop_m"]) / DISK["drop_m"]
    k2_omega_relerr = abs(omega_rk4 - k2["omega_end_rad_s"]) / max(abs(k2["omega_end_rad_s"]), 1e-15)

    # Verifikasi independen tangki: integrasi RK4 dh/dt dan perbandingan h(t).
    t_check = 0.70 * tank["t_empty_s"]
    At = tank["A_tank_m2"]
    ao = tank["A_orifice_m2"]
    Cd = tank["Cd"]
    def rhs_tank(t, h):
        return -Cd * ao / At * math.sqrt(2.0 * g * max(h, 0.0))
    h_rk4 = rk4_scalar(rhs_tank, TANK["h0_m"], 0.0, t_check, 20000)
    h_exact = float(tank_h(t_check, TANK["D_tank_m"], TANK["d_orifice_m"]))
    tank_h_relerr = abs(h_rk4 - h_exact) / h_exact

    checks = {
        "rotasi_k1_energy_residual_J": k1["energy_residual_J"],
        "rotasi_k1_no_slip_margin": k1["no_slip_margin"],
        "rotasi_k2_energy_residual_J": k2["energy_residual_J"],
        "rotasi_k2_RK4_position_relative_error": k2_position_relerr,
        "rotasi_k2_RK4_omega_relative_error": k2_omega_relerr,
        "tank_RK4_vs_analytic_h_relative_error": tank_h_relerr,
        "tank_analytic_time_s": tank["t_empty_s"],
        "tank_flow_initial_m3_s": tank["Q0_m3_s"],
        "ball_reference_mu_Pas": BALL["mu_reference_Pas"],
        "ball_reynolds": ball["Re_unbounded"],
        "ball_mu_corrected_error_percent": ball["error_corrected_percent"],
    }
    summary = {
        "about": "Simulasi model; bukan data eksperimen aktual.",
        "parameters": {"mears": MEARS, "disk": DISK, "tank": TANK, "falling_ball": BALL},
        "baseline_results": {"rotation_case_1_spiderwheel": k1,
                             "rotation_case_2_disk_hanging_mass": k2,
                             "fluid_case_1_tank_drain": tank,
                             "fluid_case_2_falling_ball_viscometer": ball},
        "checks": checks,
        "rotation_case_2_bias_sweep": k2rows,
        "tank_sweep": tankrows,
        "falling_ball_sweep": ballrows,
    }
    (OUT / "ringkasan_hasil.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    print("=== HASIL BASELINE ===")
    for key, obj in summary["baseline_results"].items():
        print(f"\n{key}")
        for k, v in obj.items():
            if isinstance(v, float):
                print(f"  {k}: {v:.8g}")
            else:
                print(f"  {k}: {v}")
    print("\n=== PEMERIKSAAN ===")
    for key, value in checks.items():
        print(f"{key}: {value:.8g}")
    print(f"\nGrafik: {PLOTS}")
    print(f"Tabel CSV: {TABLES}")


if __name__ == "__main__":
    main()
