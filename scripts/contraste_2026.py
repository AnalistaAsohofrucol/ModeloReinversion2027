"""Contraste distributivo: metodologia 2026 frente al modelo de asignacion 2027.

Compara la distribucion porcentual de recursos recomendada para 2027
(Monto_Final del ensamble y Asignacion_RF de Random Forest) con la inversion
real ejecutada en 2026 (Inv_Real_2026) y la meta del indice heredado
(Target_Inversion) para los 27 departamentos del modelo.

El analisis evalua el impacto de los cambios distributivos:
  1. Convierte las asignaciones monetarias a participaciones relativas (% sobre
     el total nacional) para comparar escenarios con presupuestos globales distintos.
  2. Mide la correlacion de Pearson (r) y el error absoluto medio en puntos
     porcentuales (MAE pp) frente a la inversion real de 2026.
  3. Identifica los departamentos con mayores divergencias distributivas y
     aquellos donde la asignacion se mantiene estable (diferencia menor a 1 pp).
  4. Exporta la comparacion detallada a data/results/07_contraste_2026.csv.

Entrada:
  - data/results/05_asignacion_final.csv

Salida:
  - data/results/07_contraste_2026.csv
"""

import pandas as pd
import numpy as np
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / 'src'))
from config import RESULTS_DIR

# ── Cargar datos ───────────────────────────────────────────────────────────────

final = pd.read_csv(RESULTS_DIR / '05_asignacion_final.csv')
deptos = final['Departamento'].values

total_inv_real = final['Inv_Real_2026'].sum()
total_stacking = final['Monto_Final'].sum()
total_rf = final['Asignacion_RF'].sum()
total_target = final['Target_Inversion'].sum()

# Participacion porcentual por departamento para comparar presupuestos de distinto tamano
pct_real = final['Inv_Real_2026'] / total_inv_real * 100
pct_stacking = final['Monto_Final'] / total_stacking * 100
pct_rf = final['Asignacion_RF'] / total_rf * 100
pct_target = final['Target_Inversion'] / total_target * 100

# ── Metricas globales ─────────────────────────────────────────────────────────

print("=" * 70)
print(" CONTRASTE 2026 — Asignacion del modelo vs Inversion Real ")
print("=" * 70)

print(f"\nTotales nacionales:")
print(f"  Target_Inversion (2027): COP ${total_target:>14,.0f}")
print(f"  Monto_Final (2027):      COP ${total_stacking:>14,.0f}")
print(f"  Asignacion_RF (2027):    COP ${total_rf:>14,.0f}")
print(f"  Inv_Real_2026:           COP ${total_inv_real:>14,.0f}")

# Correlacion de Pearson entre las participaciones porcentuales y la pauta real 2026
corr_s = np.corrcoef(pct_real, pct_stacking)[0, 1]
corr_r = np.corrcoef(pct_real, pct_rf)[0, 1]
corr_t = np.corrcoef(pct_real, pct_target)[0, 1]

print(f"\nCorrelacion de distribucion % (vs Inv_Real_2026):")
print(f"  Target_Inversion:    r = {corr_t:.4f}")
print(f"  Monto_Final:         r = {corr_s:.4f}")
print(f"  Asignacion_RF:       r = {corr_r:.4f}")

# Error absoluto medio expresado en puntos porcentuales (pp)
mae_s_pct = np.mean(np.abs(pct_stacking - pct_real))
mae_r_pct = np.mean(np.abs(pct_rf - pct_real))
mae_t_pct = np.mean(np.abs(pct_target - pct_real))

print(f"\nMAE porcentual (diferencia promedio en pp vs Inv_Real_2026):")
print(f"  Target_Inversion:    {mae_t_pct:.2f} pp")
print(f"  Monto_Final:         {mae_s_pct:.2f} pp")
print(f"  Asignacion_RF:       {mae_r_pct:.2f} pp")

# ── Tabla por departamento ────────────────────────────────────────────────────

print(f"\n{'':-<70}")
print(f"{'Departamento':22s} {'Inv_Real%':>9s} {'Target%':>9s} {'Final%':>9s} {'RF%':>9s} {'Err_T%':>7s} {'Err_F%':>7s}")
print(f"{'':-<70}")

resultados = []
for i in range(len(deptos)):
    err_t = pct_target[i] - pct_real[i]
    err_s = pct_stacking[i] - pct_real[i]
    err_r = pct_rf[i] - pct_real[i]
    resultados.append({
        'departamento': deptos[i],
        'pct_real': pct_real.iloc[i],
        'pct_target': pct_target.iloc[i],
        'pct_stacking': pct_stacking.iloc[i],
        'pct_rf': pct_rf.iloc[i],
        'err_target': err_t,
        'err_stacking': err_s,
        'err_rf': err_r,
        'abs_err_stacking': abs(err_s),
    })
    print(f"{deptos[i]:22s} {pct_real.iloc[i]:>8.2f}% {pct_target.iloc[i]:>8.2f}% "
          f"{pct_stacking.iloc[i]:>8.2f}% {pct_rf.iloc[i]:>8.2f}% "
          f"{err_t:+6.2f}% {err_s:+6.2f}%")

# ── Errores absolutos ─────────────────────────────────────────────────────────

errores = sorted(resultados, key=lambda x: x['abs_err_stacking'], reverse=True)

print(f"\n{'':-<70}")
print(" TOP 5 DIVERGENCIAS (Monto_Final vs Real 2026)")
print(f"{'':-<70}")
for r in errores[:5]:
    print(f"  {r['departamento']:22s} difiere en {r['abs_err_stacking']:.2f}pp "
          f"(real={r['pct_real']:.1f}%, modelo={r['pct_stacking']:.1f}%)")

print(f"\n{'':-<70}")
print(" TOP 5 DIVERGENCIAS (RF vs Real 2026)")
print(f"{'':-<70}")
errores_rf = sorted(resultados, key=lambda x: abs(x['err_rf']), reverse=True)
for r in errores_rf[:5]:
    print(f"  {r['departamento']:22s} difiere en {abs(r['err_rf']):.2f}pp "
          f"(real={r['pct_real']:.1f}%, modelo={r['pct_rf']:.1f}%)")

# ── Departamentos donde el modelo acierta ─────────────────────────────────────

print(f"\n{'':-<70}")
print(" DEPTOS DONDE EL MODELO ACIERTA (< 1pp de error)")
print(f"{'':-<70}")
# Margen de 1 punto porcentual (< 1 pp) para evaluar estabilidad frente a la pauta historica
aciertos = [r for r in resultados if r['abs_err_stacking'] < 1.0]
print(f"  {len(aciertos)}/{len(deptos)} departamentos con error < 1pp")
for r in aciertos:
    print(f"  {r['departamento']:22s} real={r['pct_real']:.1f}% modelo={r['pct_stacking']:.1f}%")

# ── Resumen ejecutivo ─────────────────────────────────────────────────────────

print(f"\n{'=' * 70}")
print(" RESUMEN EJECUTIVO — CONTRASTE 2026")
print(f"{'=' * 70}")

if corr_s > 0.7:
    print("  La distribucion del modelo SIGUE el patron real de inversion.")
elif corr_s > 0.5:
    print("  La distribucion del modelo se parece MODERADAMENTE al patron real.")
else:
    print("  La distribucion del modelo DIFIERE SIGNIFICATIVAMENTE del patron real.")

print(f"\n  Monto_Final correlacion: r={corr_s:.3f}")
print(f"  Asignacion_RF correlacion: r={corr_r:.3f}")
print(f"  Target correlacion:   r={corr_t:.3f}")

print(f"\n  Monto_Final MAE:  {mae_s_pct:.2f} pp por departamento")
print(f"  Asignacion_RF MAE:        {mae_r_pct:.2f} pp por departamento")
print(f"  Target MAE:    {mae_t_pct:.2f} pp por departamento")

# Guardar resultados
out = final[['Departamento']].copy()
out['Pct_Inv_Real_2026'] = pct_real
out['Pct_Target_Inversion'] = pct_target
out['Pct_Monto_Final'] = pct_stacking
out['Pct_Asignacion_RF'] = pct_rf
out['Error_Monto_Final_pp'] = pct_stacking - pct_real
out['Error_Asignacion_RF_pp'] = pct_rf - pct_real
out.to_csv(RESULTS_DIR / '07_contraste_2026.csv', index=False)
print(f"\n  Resultados guardados en: data/results/07_contraste_2026.csv")
