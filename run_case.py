#!/usr/bin/env python3
"""Menjalankan keluaran terpisah Kode A, B, atau C.
A = dua kasus dinamika rotasi; B = tangki dikuras; C = viskometer bola jatuh.
"""
import argparse, importlib.util, json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location('simulasi', Path(__file__).with_name('simulasi_fisika_terapan.py'))
sim = importlib.util.module_from_spec(spec)
spec.loader.exec_module(sim)

p = argparse.ArgumentParser(description=__doc__)
p.add_argument('--kode', choices=['A','B','C'], required=True)
a = p.parse_args()
labels = {'A':'A_rotasi', 'B':'B_tangki_dikuras', 'C':'C_viskometer_bola_jatuh'}
out = ROOT / 'hasil' / ('kode_' + labels[a.kode])
sim.OUT = out
sim.PLOTS = out / 'grafik'
sim.TABLES = out / 'tabel'
for d in (sim.OUT, sim.PLOTS, sim.TABLES): d.mkdir(parents=True, exist_ok=True)

if a.kode == 'A':
    r1, rows1 = sim.run_rotation_case_1()
    r2, rows2 = sim.run_rotation_case_2()
    data = {'kode':'A','judul':'Dinamika rotasi: Spiderwheel Mears dan piringan-massa gantung',
            'baseline_results':{'spiderwheel':r1,'disk_hanging_mass':r2},
            'sweep':{'spiderwheel':rows1,'disk_bias':rows2}}
elif a.kode == 'B':
    r, rows = sim.run_tank_case()
    data = {'kode':'B','judul':'Mekanika fluida: tangki dikuras', 'baseline_results':r, 'sweep':rows}
else:
    r, rows = sim.run_ball_case()
    data = {'kode':'C','judul':'Mekanika fluida: viskometer bola jatuh', 'baseline_results':r, 'sweep':rows}
(out / 'hasil.json').write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding='utf-8')
print(json.dumps(data['baseline_results'], indent=2, ensure_ascii=False))
print(f"\nKeluaran Kode {a.kode} tersimpan di: {out}")
