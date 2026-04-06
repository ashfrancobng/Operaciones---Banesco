# IDD-20251114194324 — Reconciliación Mora RC08 vs RC02/RC04

Análisis de inconsistencias de mora entre el reporte diario RC08 (Balance Consolidado de Deudores) y los registros individuales mensuales RC02/RC04, requerido por la **Superintendencia de Bancos (SB)**.

---

## Contexto del incidente

La SB notificó inconsistencias en la Máxima Mora Comercial del RC08 en comparación con la mora más alta de los créditos individuales en RC02 y RC04. El umbral de inconsistencia establecido es **>31 días de diferencia positiva** (RC08 supera a la referencia mensual por más de 31 días).

**Período de revisión:** Febrero 2024 – Diciembre 2025  
**Comparación:** RC08 del día D vs RC02/RC04 del cierre del mes anterior

---

## Estructura del repositorio

```
RC08/
├── comparacion_mora_v4.py       ← Script principal (producción)
├── agregar_guia_v3.py           ← Agrega hoja guía a outputs de v3
├── generar_analisis_completo.py ← Análisis con colores por severidad
├── datos/
│   ├── RC08/                    ← Archivos RC08 diarios (febrero 2024)
│   │   ├── RC08 01.02.2024.xlsx
│   │   ├── RC08 02.02.2024.xlsx
│   │   └── ... (20 archivos)
│   ├── RC01 FEBRERO 2024.xlsx   ← Catálogo: Identificacion → CodigoCredito (préstamos)
│   ├── RC02 FEBRERO  2024.xlsx  ← Mora individual por crédito (préstamos)
│   ├── RC03 FEBRERO 2024.xlsx   ← Catálogo: Identificacion → CODIGO_CREDITO (consumo/tarjeta)
│   ├── RC04 FEBRERO 2024.xlsx   ← Mora individual por crédito (tarjetas)
│   └── RC02 Y RC04 ENERO 2024 - CONSOLIDADO.xlsx  ← Referencia mensual enero 2024
├── resultados/
│   ├── inconsistencias_mora_v4.xlsx   ← Detalle completo de inconsistencias
│   ├── presentacion_v4.xlsx           ← Presentación ejecutiva (último run)
│   └── analisis_completo.xlsx         ← Análisis con severidad por colores
└── legacy/
    ├── comparacion_mora.py      ← v1: lógica original, diff absoluta
    ├── comparacion_mora_v2.py   ← v2: usa consolidado enero, diff absoluta
    ├── comparacion_mora_v3.py   ← v3: criterio Francely, diff direccional
    └── agregar_guia.py          ← Soporte para v2
```

---

## Criterio de comparación (Criterio Francely — v3/v4)

| Cartera | Referencia mensual |
|---|---|
| Comercial | MAX(dias) del cliente en RC02 enero 2024 |
| Consumo | MAX(dias) del cliente en RC02 enero 2024 |
| Hipotecaria | MAX(dias) del cliente en RC02 enero 2024 |
| Tarjeta | MAX(dias) del cliente en RC04 enero 2024 |

La diferencia es **direccional**: solo se reportan casos donde `mora_RC08 - mora_referencia > 31 días`. No se usa valor absoluto.

---

## Resultados — Febrero 2024 (run 2026-04-01)

| Cartera | Casos | Dif. Máx. | Dif. Prom. |
|---|---|---|---|
| Tarjeta | 902 | ~800 días | 90.6 días |
| Consumo | 38 | 59 días | 49.7 días |
| Comercial | 0 | — | — |
| Hipotecaria | 0 | — | — |
| **TOTAL** | **940** | | |

> **Nota:** El 12/02/2024 concentra 802 de los 940 casos (85%). Pendiente de investigación.

---

## Cómo ejecutar

```bash
py comparacion_mora_v4.py
```

Genera en `resultados/`:
- `inconsistencias_mora_v4.xlsx` — detalle por deudor con números de producto
- `presentacion_v4.xlsx` — resumen ejecutivo, top 100, top 25 por cartera, casos por fecha

---

## Fuentes de números de producto

- **Comercial / Hipotecaria** → RC01: `Identificacion` → `CodigoCredito` (diferenciado por `TipodeCredito`: "H" = Hipotecaria)
- **Consumo / Tarjeta** → RC03: `IDENTIFICACION` → `CODIGO_CREDITO`

---

## Pendientes

- [ ] Investigar el spike del 12/02/2024 (802 casos en un día)
- [ ] Confirmar por qué Comercial e Hipotecaria tienen 0 inconsistencias en v4
- [ ] Extender el análisis al rango completo: Feb 2024 – Dic 2025

---

## Equipo

**Gerencia Arquitectura Empresarial de Datos e IA — Banesco Banco Universal**
