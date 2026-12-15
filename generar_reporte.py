#!/usr/bin/env python3
"""Genera un dashboard ejecutivo autocontenido desde el Excel gerencial."""

from __future__ import annotations

import base64
import json
import math
import re
import unicodedata
from pathlib import Path
from typing import Any

import pandas as pd


ROOT = Path(__file__).resolve().parent
INPUT_FILE = ROOT / "Informe_Consolidado_Gerencial_Macroandes_2026.xlsx"
OUTPUT_FILE = ROOT / "docs" / "index.html"
LOGO_FILE = ROOT / "Logo Macroandes.png"

MONTHS = [
    "Enero",
    "Febrero",
    "Marzo",
    "Abril",
    "Mayo",
    "Junio",
    "Julio",
    "Agosto",
    "Septiembre",
    "Octubre",
    "Noviembre",
    "Diciembre",
]

UNIT_KEYS = ("constructora", "ferreteria", "aspersores")
UNIT_LABELS = {
    "constructora": "Constructora",
    "ferreteria": "Ferretería (FINA)",
    "aspersores": "Aspersores (TREINTA)",
}


def normalize(value: Any) -> str:
    """Normaliza encabezados para tolerar acentos y diferencias de puntuación."""
    text = unicodedata.normalize("NFKD", str(value))
    text = "".join(char for char in text if not unicodedata.combining(char))
    return re.sub(r"[^a-z0-9]", "", text.lower())


def find_column(frame: pd.DataFrame, expected: str) -> str:
    target = normalize(expected)
    for column in frame.columns:
        if normalize(column) == target:
            return column
    available = ", ".join(str(column) for column in frame.columns)
    raise ValueError(
        f"No se encontró la columna requerida '{expected}'. "
        f"Encabezados disponibles: {available}"
    )


def number(value: Any, context: str) -> float:
    parsed = pd.to_numeric(value, errors="coerce")
    if pd.isna(parsed):
        if pd.isna(value):
            return 0.0
        raise ValueError(f"El valor de '{context}' no es numérico: {value!r}")
    result = float(parsed)
    if not math.isfinite(result):
        raise ValueError(f"El valor de '{context}' no es finito: {value!r}")
    return result


def read_monthly_sheet(sheet_name: str) -> pd.DataFrame:
    frame = pd.read_excel(
        INPUT_FILE,
        sheet_name=sheet_name,
        skiprows=2,
        nrows=12,
        engine="openpyxl",
    )
    if len(frame) != 12:
        raise ValueError(
            f"La hoja '{sheet_name}' debe contener 12 filas mensuales; "
            f"se encontraron {len(frame)}."
        )
    return frame


def values(frame: pd.DataFrame, header: str, sheet_name: str) -> list[float]:
    column = find_column(frame, header)
    return [
        number(value, f"{sheet_name}.{header}, fila {index + 1}")
        for index, value in enumerate(frame[column].tolist())
    ]


def load_allocation() -> dict[str, float]:
    frame = pd.read_excel(
        INPUT_FILE,
        sheet_name="Configuracion",
        skiprows=3,
        nrows=3,
        engine="openpyxl",
    )
    unit_column = find_column(frame, "Unidad de Negocio")
    allocation_column = find_column(frame, "% Asignación Gasto Sede")
    allocation: dict[str, float] = {}

    for raw_unit, raw_rate in zip(frame[unit_column], frame[allocation_column]):
        normalized_unit = normalize(raw_unit)
        if "constructora" in normalized_unit:
            key = "constructora"
        elif "ferreteria" in normalized_unit:
            key = "ferreteria"
        elif "aspersores" in normalized_unit:
            key = "aspersores"
        else:
            continue
        allocation[key] = number(raw_rate, f"Configuracion.{raw_unit}")

    missing = set(UNIT_KEYS) - set(allocation)
    if missing:
        raise ValueError(
            "Faltan porcentajes de asignación para: "
            + ", ".join(UNIT_LABELS[key] for key in sorted(missing))
        )
    if any(rate < 0 for rate in allocation.values()):
        raise ValueError("Los porcentajes de asignación no pueden ser negativos.")
    if not math.isclose(sum(allocation.values()), 1.0, abs_tol=0.001):
        raise ValueError(
            "Los porcentajes de asignación de sede deben sumar 100%; "
            f"suman {sum(allocation.values()):.2%}."
        )
    return allocation


def process_workbook() -> dict[str, Any]:
    if not INPUT_FILE.is_file():
        raise FileNotFoundError(f"No se encontró el archivo de entrada: {INPUT_FILE}")

    allocation = load_allocation()
    construction = read_monthly_sheet("1_Constructora")
    hardware = read_monthly_sheet("2_Ferreteria_FINA")
    sprinklers = read_monthly_sheet("3_Aspersores_TREINTA")
    headquarters = read_monthly_sheet("4_Gastos_Sede")

    month_column = find_column(construction, "Mes")
    period_column = find_column(construction, "Periodo (YYYY-MM)")
    construction_revenue = values(
        construction, "Facturación / Valuaciones ($)", "1_Constructora"
    )
    construction_costs = [
        values(construction, header, "1_Constructora")
        for header in (
            "Costo Materiales Directos ($)",
            "Mano de Obra Directa ($)",
            "Subcontratos y Equipos ($)",
            "Gastos Operativos Obra ($)",
        )
    ]
    construction_receivables = values(
        construction, "Cuentas por Cobrar Obras ($)", "1_Constructora"
    )

    hardware_gross = values(hardware, "Ventas Brutas FINA ($)", "2_Ferreteria_FINA")
    hardware_returns = values(
        hardware, "Devoluciones / Descuentos ($)", "2_Ferreteria_FINA"
    )
    hardware_cost = values(
        hardware, "Costo de Mercancía Vendida ($)", "2_Ferreteria_FINA"
    )
    hardware_expenses = values(
        hardware, "Gastos Operativos Tienda ($)", "2_Ferreteria_FINA"
    )
    hardware_inventory = values(
        hardware, "Valor Inventario Cierre ($)", "2_Ferreteria_FINA"
    )
    hardware_receivables = values(
        hardware, "Cuentas por cobrar", "2_Ferreteria_FINA"
    )

    sprinkler_revenue = values(
        sprinklers, "Ventas Totales TREINTA ($)", "3_Aspersores_TREINTA"
    )
    sprinkler_costs = [
        values(sprinklers, header, "3_Aspersores_TREINTA")
        for header in (
            "Costo Productos Vendidos ($)",
            "Fletes y Logística Mayorista ($)",
            "Comisiones y Gastos Venta ($)",
        )
    ]
    sprinkler_receivables = values(
        sprinklers, "Cartera por Cobrar (Fiado TREINTA) ($)", "3_Aspersores_TREINTA"
    )
    sprinkler_inventory = values(
        sprinklers, "Inventario Disponible ($)", "3_Aspersores_TREINTA"
    )

    headquarters_costs = [
        values(headquarters, header, "4_Gastos_Sede")
        for header in (
            "Arriendo / Condominio ($)",
            "Nómina Administrativa Sede ($)",
            "Servicios (Luz, Agua, Internet) ($)",
            "Papelería y Otros Oficina ($)",
        )
    ]

    months: list[dict[str, Any]] = []
    for index in range(12):
        revenue_hardware = hardware_gross[index] - hardware_returns[index]
        profit_construction = construction_revenue[index] - sum(
            costs[index] for costs in construction_costs
        )
        profit_hardware = (
            revenue_hardware - hardware_cost[index] - hardware_expenses[index]
        )
        profit_sprinklers = sprinkler_revenue[index] - sum(
            costs[index] for costs in sprinkler_costs
        )
        headquarters_expense = sum(costs[index] for costs in headquarters_costs)
        units = {
            "constructora": {
                "revenue": construction_revenue[index],
                "operatingProfit": profit_construction,
                "receivables": construction_receivables[index],
                "inventory": 0.0,
            },
            "ferreteria": {
                "revenue": revenue_hardware,
                "operatingProfit": profit_hardware,
                "receivables": hardware_receivables[index],
                "inventory": hardware_inventory[index],
            },
            "aspersores": {
                "revenue": sprinkler_revenue[index],
                "operatingProfit": profit_sprinklers,
                "receivables": sprinkler_receivables[index],
                "inventory": sprinkler_inventory[index],
            },
        }
        total_revenue = sum(unit["revenue"] for unit in units.values())
        raw_month = construction.iloc[index][month_column]
        month_name = str(raw_month).strip()
        if month_name.lower() not in {month.lower() for month in MONTHS}:
            raise ValueError(f"Mes no reconocido en la hoja Constructora: {raw_month!r}")
        raw_period = construction.iloc[index][period_column]
        period = str(raw_period).strip()
        months.append(
            {
                "name": month_name,
                "period": period,
                "quarter": f"Q{(index // 3) + 1}",
                "headquartersExpense": headquarters_expense,
                "units": units,
                "totalRevenue": total_revenue,
            }
        )

    active_months = [month for month in months if month["totalRevenue"] > 0]
    if not active_months:
        active_months = months[:1]
    return {
        "months": active_months,
        "allocation": allocation,
        "units": UNIT_LABELS,
        "generatedAt": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M"),
    }


HTML_TEMPLATE = r"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="description" content="Dashboard ejecutivo de resultados de Inversora Macroandes.">
  <title>Reporte de resultados Inversora Macroandes</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.7/dist/chart.umd.min.js"></script>
  <style>
    :root {
      color-scheme: light;
      --background: #F4F6F7;
      --card: #FFFFFF;
      --border: #D8E0E5;
      --ink: #183B4E;
      --muted: #627B86;
      --petroleo: #2E5B66;
      --teal: #2A9D8F;
      --mostaza: #E9C46A;
      --coral: #E76F51;
      --pizarra: #6D6875;
      --arena: #F3E9D2;
      --shadow: 0 8px 24px rgba(24, 59, 78, .10);
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      background: var(--background);
      color: var(--ink);
      font: 15px/1.5 Inter, ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif;
    }
    .page { width: min(1440px, calc(100% - 40px)); margin: 0 auto; padding: 34px 0 48px; }
    .topline { display: flex; justify-content: space-between; gap: 20px; align-items: flex-start; margin-bottom: 24px; }
    .brand { display: flex; align-items: center; gap: 16px; }
    .brand-logo { width: 88px; height: 88px; object-fit: contain; }
    .eyebrow { color: var(--muted); font-size: 12px; font-weight: 750; letter-spacing: .12em; text-transform: uppercase; }
    h1 { margin: 5px 0 4px; font-size: clamp(25px, 3vw, 36px); line-height: 1.18; letter-spacing: -.035em; }
    .subtitle { margin: 0; color: var(--muted); }
    .header-actions { display: flex; flex-direction: column; align-items: flex-end; gap: 12px; }
    .updated { color: var(--muted); font-size: 12px; white-space: nowrap; }
    .print-button { display: inline-flex; align-items: center; gap: 8px; padding: 10px 15px; border: 0; border-radius: 10px; background: var(--petroleo); color: #fff; cursor: pointer; font-size: 13px; font-weight: 700; }
    .print-button:hover { background: #214650; }
    .panel, .kpi, .chart-card, .table-card { background: var(--card); border: 1px solid var(--border); border-radius: 16px; box-shadow: var(--shadow); }
    .filters { display: grid; grid-template-columns: minmax(230px, .75fr) 2fr auto; gap: 20px; align-items: end; padding: 18px 20px; margin-bottom: 20px; }
    .filter-label { display: block; margin-bottom: 8px; color: var(--ink); font-size: 12px; font-weight: 700; }
    select, button { font: inherit; }
    select { width: 100%; min-height: 42px; padding: 8px 36px 8px 12px; border: 1px solid var(--border); border-radius: 10px; background: #fff; color: var(--ink); }
    .pills { display: flex; flex-wrap: wrap; gap: 8px; }
    .pill { min-height: 38px; padding: 7px 12px; border: 1px solid var(--border); border-radius: 999px; background: #fff; color: var(--ink); cursor: pointer; font-size: 13px; font-weight: 650; transition: .15s ease; }
    .pill:hover { border-color: var(--mostaza); }
    .pill.active { color: #183B4E; background: #DDEBF0; border-color: var(--petroleo); }
    .reset { min-height: 40px; padding: 8px 13px; color: var(--ink); background: #fff; border: 1px solid var(--border); border-radius: 10px; cursor: pointer; font-size: 13px; font-weight: 700; white-space: nowrap; }
    .reset:hover { background: var(--arena); }
    .month-menu { position: relative; margin-top: 8px; }
    .month-menu summary { display: flex; align-items: center; justify-content: space-between; min-height: 42px; padding: 8px 12px; border: 1px solid var(--border); border-radius: 10px; background: #fff; color: var(--ink); cursor: pointer; font-size: 12px; font-weight: 700; list-style: none; }
    .month-menu summary::-webkit-details-marker { display: none; }
    .month-menu summary::after { content: "▾"; font-size: 13px; }
    .month-menu[open] summary::after { content: "▴"; }
    .month-menu-content { position: absolute; z-index: 10; width: min(620px, calc(100vw - 64px)); margin-top: 6px; padding: 12px; border: 1px solid var(--border); border-radius: 12px; background: #fff; box-shadow: var(--shadow); }
    .month-filter-header { display: flex; align-items: center; justify-content: space-between; gap: 12px; margin-bottom: 8px; }
    .month-filter-header .filter-label { margin-bottom: 0; }
    .month-actions { display: flex; gap: 6px; }
    .month-all { padding: 5px 10px; border: 1px solid var(--border); border-radius: 8px; background: #fff; color: var(--ink); cursor: pointer; font-size: 12px; font-weight: 700; }
    .month-all:hover { background: var(--arena); }
    .month-options { display: flex; flex-wrap: wrap; gap: 8px; }
    .month-option { display: inline-flex; align-items: center; gap: 7px; min-height: 36px; padding: 7px 11px; border: 1px solid var(--border); border-radius: 999px; background: #fff; color: var(--ink); cursor: pointer; font-size: 12px; font-weight: 650; }
    .month-option:has(input:checked) { color: #183B4E; background: #DDEBF0; border-color: var(--petroleo); }
    .month-option input { width: 14px; height: 14px; margin: 0; accent-color: var(--ink); }
    .kpis { display: grid; grid-template-columns: repeat(6, minmax(0, 1fr)); gap: 14px; margin-bottom: 20px; }
    .kpi { min-height: 138px; padding: 17px 18px; border: 1px solid var(--accent, var(--petroleo)); border-top-width: 4px; }
    .kpi-label { color: var(--muted); font-size: 12px; font-weight: 700; }
    .kpi-value { margin: 12px 0 7px; font-size: clamp(19px, 2vw, 26px); line-height: 1.1; font-weight: 780; letter-spacing: -.035em; overflow-wrap: anywhere; }
    .kpi-note { display: inline-flex; align-items: center; gap: 5px; padding: 3px 8px; border-radius: 999px; background: var(--arena); color: var(--ink); font-size: 11px; font-weight: 700; }
    .kpi-note.positive { background: #DDF3EE; color: #17685E; }
    .kpi-note.negative { background: #FBE2DC; color: #A23F28; }
    .charts { display: grid; grid-template-columns: minmax(0, 1.65fr) minmax(290px, .85fr); gap: 16px; margin-bottom: 16px; }
    .chart-card { min-width: 0; padding: 18px 20px; }
    .chart-card.wide { grid-column: 1 / -1; }
    .card-heading { display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; margin-bottom: 14px; }
    h2 { margin: 0; font-size: 16px; line-height: 1.3; letter-spacing: -.015em; }
    .card-description { margin: 4px 0 0; color: var(--muted); font-size: 12px; }
    .canvas-wrap { position: relative; height: 300px; }
    .canvas-wrap.short { height: 275px; }
    .table-card { padding: 18px 20px; }
    .table-scroll { overflow-x: auto; }
    table { width: 100%; border-collapse: collapse; min-width: 800px; }
    th { padding: 11px 12px; color: var(--muted); background: #EEF3F5; text-align: left; font-size: 11px; letter-spacing: .035em; text-transform: uppercase; white-space: nowrap; }
    td { padding: 13px 12px; border-bottom: 1px solid #E1E8EC; font-size: 13px; white-space: nowrap; }
    tbody tr:last-child td { border-bottom: 0; }
    th.numeric, td.numeric { text-align: right; font-variant-numeric: tabular-nums; }
    .unit-cell { display: flex; align-items: center; gap: 9px; font-weight: 700; }
    .dot { width: 9px; height: 9px; flex: 0 0 9px; border-radius: 50%; background: var(--dot); }
    .status { display: inline-flex; align-items: center; gap: 6px; padding: 4px 9px; border-radius: 999px; font-size: 11px; font-weight: 750; }
    .status::before { content: ""; width: 6px; height: 6px; border-radius: 50%; background: currentColor; }
    .status.profit { color: #17685E; background: #DDF3EE; }
    .status.loss { color: #A23F28; background: #FBE2DC; }
    .empty { padding: 28px 12px; color: var(--muted); text-align: center; }
    .footnote { margin: 14px 2px 0; color: var(--muted); font-size: 11px; }
    .executive-summary { margin: 0 0 20px; padding: 17px 20px; border: 1px solid #BFD3DA; border-left: 4px solid var(--teal); border-radius: 12px; background: #fff; }
    .executive-summary h2 { margin-bottom: 5px; font-size: 14px; }
    .executive-summary p { margin: 0; color: var(--ink); }
    .executive-summary .summary-context { margin-top: 7px; color: var(--muted); font-size: 11px; }
    @page { size: A4 portrait; margin: 14mm; }
    @media print {
      body { background: #fff; color: var(--ink); font-size: 10pt; print-color-adjust: exact; -webkit-print-color-adjust: exact; }
      .page { width: 100%; padding: 0; }
      .header-actions, .filters, .charts { display: none !important; }
      .topline { margin-bottom: 14px; }
      h1 { font-size: 22pt; }
      .subtitle { font-size: 10pt; }
      .kpis { grid-template-columns: repeat(6, minmax(0, 1fr)); gap: 7px; margin-bottom: 12px; }
      .kpi { min-height: 0; padding: 10px; border-radius: 8px; box-shadow: none; break-inside: avoid; }
      .kpi-label { font-size: 8pt; }
      .kpi-value { margin: 8px 0 4px; font-size: 12pt; }
      .kpi-note { padding: 2px 5px; font-size: 7pt; }
      .executive-summary { margin-bottom: 12px; padding: 12px 14px; break-inside: avoid; }
      .table-card { padding: 12px; border-radius: 8px; box-shadow: none; break-inside: avoid; }
      .card-heading { margin-bottom: 8px; }
      h2 { font-size: 12pt; }
      .card-description { font-size: 8pt; }
      .table-scroll { overflow: visible; }
      table { width: 100%; min-width: 0; }
      th { padding: 7px 5px; font-size: 7pt; white-space: normal; }
      td { padding: 8px 5px; font-size: 8pt; white-space: normal; }
      .unit-cell { gap: 5px; }
      .status { padding: 3px 6px; font-size: 7pt; }
      .footnote { margin-top: 8px; font-size: 7pt; }
    }
    @media (max-width: 1050px) {
      .kpis { grid-template-columns: repeat(3, minmax(0, 1fr)); }
      .filters { grid-template-columns: 1fr 2fr; }
      .reset-wrap { grid-column: 1 / -1; }
    }
    @media (max-width: 700px) {
      .page { width: min(100% - 24px, 600px); padding-top: 23px; }
      .topline { display: block; }
      .header-actions { align-items: flex-start; margin-top: 10px; }
      .filters { grid-template-columns: 1fr; gap: 15px; padding: 15px; }
      .reset-wrap { grid-column: auto; }
      .reset { width: 100%; }
      .kpis { grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 10px; }
      .kpi { min-height: 126px; padding: 14px; }
      .kpi-value { font-size: 20px; }
      .charts { grid-template-columns: 1fr; gap: 12px; }
      .chart-card.wide { grid-column: auto; }
      .chart-card, .table-card { padding: 15px; }
      .canvas-wrap, .canvas-wrap.short { height: 255px; }
    }
    @media (max-width: 390px) {
      .kpis { grid-template-columns: 1fr; }
      .kpi { min-height: 112px; }
    }
  </style>
</head>
<body>
  <main class="page">
    <header class="topline">
      <div class="brand">
        <img class="brand-logo" src="__LOGO_DATA_URI__" alt="Logo de Inversora Macroandes">
        <div>
          <div class="eyebrow">Panel ejecutivo · 2026</div>
          <h1>Reporte de resultados Inversora Macroandes</h1>
          <p class="subtitle">Rentabilidad, asignación de sede y capital operativo por unidad de negocio.</p>
        </div>
      </div>
      <div class="header-actions">
        <div class="updated">Datos generados: <span id="generated-at"></span></div>
        <button type="button" class="print-button" id="print-report" aria-label="Imprimir reporte o guardarlo como PDF">
          <span aria-hidden="true">▣</span> Imprimir / Guardar PDF
        </button>
      </div>
    </header>

    <section class="panel filters" aria-label="Filtros del dashboard">
      <div>
        <span class="filter-label">Periodo</span>
        <details class="month-menu" id="month-menu">
          <summary id="month-menu-summary">Todos los meses cerrados</summary>
          <div class="month-menu-content">
            <div class="month-filter-header">
              <span class="filter-label">Meses específicos</span>
              <div class="month-actions">
                <button type="button" class="month-all" id="select-all-months">Seleccionar todos</button>
                <button type="button" class="month-all" id="clear-all-months">Desmarcar todos</button>
              </div>
            </div>
            <div class="month-options" id="month-filters" role="group" aria-label="Seleccionar uno o varios meses"></div>
          </div>
        </details>
      </div>
      <div>
        <span class="filter-label">Unidad de negocio</span>
        <div class="pills" id="unit-filters" role="group" aria-label="Filtrar por unidad de negocio">
          <button type="button" class="pill active" data-unit="all">Todas las Unidades</button>
          <button type="button" class="pill" data-unit="constructora">Constructora</button>
          <button type="button" class="pill" data-unit="ferreteria">Ferretería (FINA)</button>
          <button type="button" class="pill" data-unit="aspersores">Aspersores (TREINTA)</button>
        </div>
      </div>
      <div class="reset-wrap">
        <button type="button" class="reset" id="reset-filters">Restablecer Filtros</button>
      </div>
    </section>

    <section class="kpis" aria-label="Indicadores clave">
      <article class="kpi" style="--accent: var(--petroleo)">
        <div class="kpi-label">Ingresos Totales</div>
        <div class="kpi-value" id="kpi-revenue">$0.00</div>
        <span class="kpi-note" id="kpi-revenue-note">Periodo seleccionado</span>
      </article>
      <article class="kpi" style="--accent: var(--coral)">
        <div class="kpi-label">Costos y Gastos</div>
        <div class="kpi-value" id="kpi-costs">$0.00</div>
        <span class="kpi-note">Ingresos − utilidad operativa</span>
      </article>
      <article class="kpi" style="--accent: var(--mostaza)">
        <div class="kpi-label">Utilidad Operativa</div>
        <div class="kpi-value" id="kpi-operating">$0.00</div>
        <span class="kpi-note" id="kpi-operating-note">Antes de gasto de sede</span>
      </article>
      <article class="kpi" style="--accent: var(--pizarra)">
        <div class="kpi-label">Gasto Sede Aplicado</div>
        <div class="kpi-value" id="kpi-overhead">$0.00</div>
        <span class="kpi-note" id="kpi-overhead-note">Cuota prorrateada</span>
      </article>
      <article class="kpi" style="--accent: var(--teal)">
        <div class="kpi-label">Utilidad Neta Real</div>
        <div class="kpi-value" id="kpi-net">$0.00</div>
        <span class="kpi-note" id="kpi-margin">Margen neto: 0.0%</span>
      </article>
      <article class="kpi" style="--accent: var(--petroleo)">
        <div class="kpi-label">Capital en Calle</div>
        <div class="kpi-value" id="kpi-capital">$0.00</div>
        <span class="kpi-note" id="kpi-capital-note">CxC + inventario</span>
      </article>
    </section>

    <section class="executive-summary" aria-labelledby="summary-heading">
      <h2 id="summary-heading">Resumen ejecutivo</h2>
      <p id="executive-summary-text" aria-live="polite"></p>
      <p class="summary-context" id="summary-context"></p>
    </section>

    <section class="charts" aria-label="Análisis visual">
      <article class="chart-card wide">
        <div class="card-heading">
          <div>
            <h2>Evolución mensual de resultados</h2>
            <p class="card-description">Ingresos, utilidad operativa y utilidad neta real.</p>
          </div>
        </div>
        <div class="canvas-wrap"><canvas id="trend-chart" aria-label="Evolución mensual" role="img"></canvas></div>
      </article>
      <article class="chart-card">
        <div class="card-heading">
          <div>
            <h2>Participación de ingresos</h2>
            <p class="card-description">Distribución por unidad de negocio.</p>
          </div>
        </div>
        <div class="canvas-wrap short"><canvas id="share-chart" aria-label="Participación de ingresos por unidad" role="img"></canvas></div>
      </article>
      <article class="chart-card">
        <div class="card-heading">
          <div>
            <h2>Rentabilidad neta por unidad</h2>
            <p class="card-description">Utilidad después del prorrateo de sede.</p>
          </div>
        </div>
        <div class="canvas-wrap short"><canvas id="profit-chart" aria-label="Rentabilidad neta por unidad" role="img"></canvas></div>
      </article>
    </section>

    <section class="table-card">
      <div class="card-heading">
        <div>
          <h2>Rentabilidad ejecutiva por unidad</h2>
          <p class="card-description">El gasto de sede se distribuye según la configuración del libro.</p>
        </div>
      </div>
      <div class="table-scroll">
        <table>
          <thead>
            <tr>
              <th>Unidad de negocio</th>
              <th class="numeric">Ingresos</th>
              <th class="numeric">Utilidad operativa</th>
              <th class="numeric">% prorrateo</th>
              <th class="numeric">Gasto sede aplicado</th>
              <th class="numeric">Utilidad neta</th>
              <th>Estado</th>
            </tr>
          </thead>
          <tbody id="unit-table"></tbody>
        </table>
      </div>
      <p class="footnote">Utilidad neta real = utilidad operativa − gasto de sede asignado. Al filtrar un mes, el capital en calle muestra el valor exacto de cuentas por cobrar e inventario; para varios meses se usa el promedio de los meses con cifras por unidad y “Todas las unidades” suma los capitales de cada unidad.</p>
    </section>
  </main>
  <script id="dashboard-data" type="application/json">__DASHBOARD_DATA__</script>
  <script>
    "use strict";
    const DATA = JSON.parse(document.getElementById("dashboard-data").textContent);
    const UNIT_ORDER = ["constructora", "ferreteria", "aspersores"];
    const UNIT_COLORS = {
      constructora: "#2E5B66",
      ferreteria: "#2A9D8F",
      aspersores: "#E9C46A"
    };
    const ALL_MONTHS = DATA.months;
    const money = new Intl.NumberFormat("en-US", {
      style: "currency", currency: "USD", minimumFractionDigits: 2, maximumFractionDigits: 2
    });
    const percent = new Intl.NumberFormat("es-CO", { maximumFractionDigits: 1 });
    let selectedUnit = "all";
    let selectedPeriod = "all";
    let trendChart;
    let shareChart;
    let profitChart;
    document.getElementById("generated-at").textContent = DATA.generatedAt;
    const monthFilters = document.getElementById("month-filters");
    const monthMenuSummary = document.getElementById("month-menu-summary");
    const monthMenu = document.getElementById("month-menu");
    function updateMonthMenuSummary() {
      const count = monthFilters.querySelectorAll("input:checked").length;
      if (selectedPeriod === "custom") {
        monthMenuSummary.textContent = `${count} mes${count === 1 ? "" : "es"} seleccionado${count === 1 ? "" : "s"}`;
        return;
      }
      monthMenuSummary.textContent = "Todos los meses";
    }
    ALL_MONTHS.forEach(month => {
      const label = document.createElement("label");
      label.className = "month-option";
      const checkbox = document.createElement("input");
      checkbox.type = "checkbox";
      checkbox.value = month.period;
      checkbox.checked = true;
      checkbox.setAttribute("aria-label", month.name);
      label.append(checkbox, document.createTextNode(month.name));
      monthFilters.appendChild(label);
    });
    updateMonthMenuSummary();

    function selectedMonths() {
      if (selectedPeriod === "custom") {
        const selectedPeriods = new Set(
          Array.from(monthFilters.querySelectorAll("input:checked"), input => input.value)
        );
        return ALL_MONTHS.filter(month => selectedPeriods.has(month.period));
      }
      if (selectedPeriod === "all") return ALL_MONTHS;
      return ALL_MONTHS;
    }

    function aggregate(months, unitKey) {
      const keys = unitKey === "all" ? UNIT_ORDER : [unitKey];
      const totals = keys.reduce((total, key) => {
        const unit = monthUnitTotals(months, key);
        total.revenue += unit.revenue;
        total.operatingProfit += unit.operatingProfit;
        total.overhead += unit.overhead;
        total.netProfit += unit.netProfit;
        total.capital += unit.capital;
        return total;
      }, { revenue: 0, operatingProfit: 0, overhead: 0, netProfit: 0, capital: 0 });
      return totals;
    }

    function monthUnitTotals(months, unitKey) {
      const totals = months.reduce((total, month) => {
        const unit = month.units[unitKey];
        const overhead = month.headquartersExpense * DATA.allocation[unitKey];
        total.revenue += unit.revenue;
        total.operatingProfit += unit.operatingProfit;
        total.overhead += overhead;
        total.netProfit += unit.operatingProfit - overhead;
        const capital = unit.receivables + unit.inventory;
        if (capital !== 0) {
          total.capital += capital;
          total.capitalMonths += 1;
        }
        return total;
      }, { revenue: 0, operatingProfit: 0, overhead: 0, netProfit: 0, capital: 0, capitalMonths: 0 });
      totals.capital = months.length === 1
        ? totals.capital
        : totals.capitalMonths
          ? totals.capital / totals.capitalMonths
          : 0;
      return totals;
    }

    function renderKpis(months) {
      const totals = aggregate(months, selectedUnit);
      const margin = totals.revenue ? (totals.netProfit / totals.revenue) * 100 : 0;
      document.getElementById("kpi-revenue").textContent = money.format(totals.revenue);
      document.getElementById("kpi-costs").textContent =
        money.format(totals.revenue - totals.operatingProfit);
      document.getElementById("kpi-operating").textContent = money.format(totals.operatingProfit);
      document.getElementById("kpi-overhead").textContent = money.format(totals.overhead);
      document.getElementById("kpi-net").textContent = money.format(totals.netProfit);
      document.getElementById("kpi-capital").textContent = money.format(totals.capital);
      document.getElementById("kpi-capital-note").textContent =
        months.length === 1
          ? "Valor exacto del mes"
          : selectedUnit === "all"
            ? "Suma de unidades"
            : "Promedio mensual";
      const marginBadge = document.getElementById("kpi-margin");
      marginBadge.textContent = `Margen neto: ${percent.format(margin)}%`;
      marginBadge.className = `kpi-note ${totals.netProfit < 0 ? "negative" : "positive"}`;
      document.getElementById("kpi-net").style.color = totals.netProfit < 0 ? "#A23F28" : "#183B4E";
      renderExecutiveSummary(months, totals, margin);
    }

    function renderExecutiveSummary(months, totals, margin) {
      const period = monthMenuSummary.textContent;
      const scope = selectedUnit === "all" ? "el conjunto de unidades" : DATA.units[selectedUnit];
      const monthNames = months.map(month => month.name).join(", ");
      document.getElementById("summary-context").textContent =
        `Periodo: ${period} · Unidad: ${selectedUnit === "all" ? "Todas las unidades" : DATA.units[selectedUnit]} · Meses incluidos: ${monthNames || "sin actividad"}`;
      let summary;
      if (!months.length || totals.revenue === 0) {
        summary = `No hay ingresos registrados para ${scope} en ${period.toLowerCase()}.`;
      } else {
        const status = totals.netProfit >= 0 ? "rentable" : "en déficit";
        summary = `En ${period.toLowerCase()}, ${scope} generó ${money.format(totals.revenue)} en ingresos y ${money.format(totals.netProfit)} de utilidad neta real, con un margen neto de ${percent.format(margin)}%.`;
        if (selectedUnit === "all") {
          const ranking = UNIT_ORDER
            .map(key => ({ key, totals: monthUnitTotals(months, key) }))
            .sort((left, right) => right.totals.netProfit - left.totals.netProfit);
          if (ranking.length) {
            const leader = ranking[0];
            summary += ` ${DATA.units[leader.key]} presenta la mayor utilidad neta (${money.format(leader.totals.netProfit)}).`;
          }
        } else {
          summary += ` La unidad se encuentra ${status} después de aplicar su prorrateo de gasto de sede.`;
        }
      }
      document.getElementById("executive-summary-text").textContent = summary;
    }

    function renderTable(months) {
      const keys = selectedUnit === "all" ? UNIT_ORDER : [selectedUnit];
      const body = document.getElementById("unit-table");
      if (!months.length) {
        body.innerHTML = '<tr><td class="empty" colspan="7">No hay meses activos en el periodo seleccionado.</td></tr>';
        return;
      }
      body.innerHTML = keys.map(key => {
        const totals = monthUnitTotals(months, key);
        const rate = DATA.allocation[key];
        const profitable = totals.netProfit >= 0;
        return `<tr>
          <td><span class="unit-cell"><span class="dot" style="--dot:${UNIT_COLORS[key]}"></span>${DATA.units[key]}</span></td>
          <td class="numeric">${money.format(totals.revenue)}</td>
          <td class="numeric">${money.format(totals.operatingProfit)}</td>
          <td class="numeric">${percent.format(rate * 100)}%</td>
          <td class="numeric">${money.format(totals.overhead)}</td>
          <td class="numeric"><strong>${money.format(totals.netProfit)}</strong></td>
          <td><span class="status ${profitable ? "profit" : "loss"}">${profitable ? "Rentable" : "Déficit"}</span></td>
        </tr>`;
      }).join("");
    }

    function chartOptions(currencyAxis = true) {
      return {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: "index", intersect: false },
        layout: { padding: { top: 22 } },
        plugins: {
          legend: { position: "bottom", labels: { usePointStyle: true, boxWidth: 8, padding: 16, color: "#183B4E" } },
          tooltip: { callbacks: { label: item => `${item.dataset.label}: ${money.format(item.raw || 0)}` } },
          barValueLabels: { enabled: true }
        },
        scales: {
          x: { grid: { display: false }, ticks: { color: "#627B86" } },
          y: {
            beginAtZero: true,
            grid: { color: "#E1E8EC" },
            ticks: {
              color: "#627B86",
              callback: value => currencyAxis ? `$${Number(value).toLocaleString("en-US")}` : value
            }
          }
        }
      };
    }

    const barValueLabels = {
      id: "barValueLabels",
      afterDatasetsDraw(chart) {
        const options = chart.options.plugins?.barValueLabels;
        if (!options?.enabled) return;
        const context = chart.ctx;
        context.save();
        context.fillStyle = "#183B4E";
        context.font = '600 10px Inter, ui-sans-serif, system-ui, sans-serif';
        context.textBaseline = "middle";
        chart.data.datasets.forEach((dataset, datasetIndex) => {
          if (dataset.type && dataset.type !== "bar") return;
          const meta = chart.getDatasetMeta(datasetIndex);
          meta.data.forEach((element, dataIndex) => {
            const value = dataset.data[dataIndex];
            if (value === null || value === undefined) return;
            const label = money.format(value);
            if (chart.options.indexAxis === "y") {
              const isNegative = value < 0;
              context.textAlign = isNegative ? "right" : "left";
              context.fillText(label, element.x + (isNegative ? -6 : 6), element.y);
            } else {
              context.textAlign = "center";
              context.fillText(label, element.x, element.y + (value < 0 ? 14 : -10));
            }
          });
        });
        context.restore();
      }
    };

    function renderCharts(months) {
      if (typeof Chart === "undefined") {
        document.querySelectorAll(".canvas-wrap").forEach(wrap => {
          wrap.innerHTML = '<p class="empty">No se pudo cargar Chart.js. Verifique la conexión a internet.</p>';
        });
        return;
      }
      const labels = months.map(month => month.name);
      const keys = selectedUnit === "all" ? UNIT_ORDER : [selectedUnit];
      const monthlySeries = (field, transform = value => value) => months.map(month =>
        keys.reduce((sum, key) => sum + transform(month.units[key][field], month, key), 0)
      );
      const operating = monthlySeries("operatingProfit");
      const net = months.map((month, index) => operating[index] -
        keys.reduce((sum, key) => sum + month.headquartersExpense * DATA.allocation[key], 0));
      const trendData = {
        labels,
        datasets: [
          { type: "bar", label: "Ingresos", data: monthlySeries("revenue"), backgroundColor: "#2E5B66", borderRadius: 5, order: 2 },
          { type: "bar", label: "Utilidad operativa", data: operating, backgroundColor: "#E9C46A", borderRadius: 5, order: 2 },
          { type: "line", label: "Utilidad neta real", data: net, borderColor: "#E76F51", backgroundColor: "#E76F51", pointBackgroundColor: "#E76F51", pointRadius: 4, tension: .28, order: 1 }
        ]
      };
      if (trendChart) trendChart.destroy();
      trendChart = new Chart(document.getElementById("trend-chart"), {
        type: "bar", data: trendData, options: chartOptions(), plugins: [barValueLabels]
      });

      const unitTotals = UNIT_ORDER.map(key => monthUnitTotals(months, key));
      const visibleIndexes = selectedUnit === "all" ? [0, 1, 2] : [UNIT_ORDER.indexOf(selectedUnit)];
      const shareValues = visibleIndexes.map(index => unitTotals[index].revenue);
      if (shareChart) shareChart.destroy();
      shareChart = new Chart(document.getElementById("share-chart"), {
        type: "doughnut",
        data: {
          labels: visibleIndexes.map(index => DATA.units[UNIT_ORDER[index]]),
          datasets: [{
            data: shareValues,
            backgroundColor: visibleIndexes.map(index => UNIT_COLORS[UNIT_ORDER[index]]),
            borderColor: "#FFFFFF", borderWidth: 4, hoverOffset: 6
          }]
        },
        options: {
          responsive: true, maintainAspectRatio: false, cutout: "64%",
          plugins: {
            legend: { position: "bottom", labels: { usePointStyle: true, boxWidth: 8, padding: 14, color: "#183B4E" } },
            tooltip: { callbacks: { label: item => {
              const total = item.dataset.data.reduce((sum, value) => sum + value, 0);
              const share = total ? (item.raw / total) * 100 : 0;
              return `${item.label}: ${money.format(item.raw)} (${percent.format(share)}%)`;
            } } }
          }
        }
      });

      const profitValues = visibleIndexes.map(index => unitTotals[index].netProfit);
      if (profitChart) profitChart.destroy();
      profitChart = new Chart(document.getElementById("profit-chart"), {
        type: "bar",
        data: {
          labels: visibleIndexes.map(index => DATA.units[UNIT_ORDER[index]]),
          datasets: [{
            label: "Utilidad neta real",
            data: profitValues,
            backgroundColor: profitValues.map(value => value >= 0 ? "#2A9D8F" : "#E76F51"),
            borderRadius: 5,
            barThickness: 28
          }]
        },
        options: {
          ...chartOptions(),
          indexAxis: "y",
          plugins: { ...chartOptions().plugins, legend: { display: false }, barValueLabels: { enabled: true } },
          scales: {
            x: { grid: { color: "#E1E8EC" }, ticks: { color: "#627B86", callback: value => `$${Number(value).toLocaleString("en-US")}` } },
            y: { grid: { display: false }, ticks: { color: "#183B4E" } }
          }
        },
        plugins: [barValueLabels]
      });
    }

    function render() {
      const months = selectedMonths();
      renderKpis(months);
      renderTable(months);
      renderCharts(months);
    }

    monthFilters.addEventListener("change", () => {
      selectedPeriod = "custom";
      updateMonthMenuSummary();
      render();
    });
    document.getElementById("select-all-months").addEventListener("click", () => {
      monthFilters.querySelectorAll("input").forEach(input => {
        input.checked = true;
      });
      selectedPeriod = "all";
      updateMonthMenuSummary();
      monthMenu.open = false;
      render();
    });
    document.getElementById("clear-all-months").addEventListener("click", () => {
      monthFilters.querySelectorAll("input").forEach(input => {
        input.checked = false;
      });
      selectedPeriod = "custom";
      updateMonthMenuSummary();
      render();
    });
    document.getElementById("print-report").addEventListener("click", () => window.print());
    document.getElementById("unit-filters").addEventListener("click", event => {
      const button = event.target.closest("button[data-unit]");
      if (!button) return;
      selectedUnit = button.dataset.unit;
      document.querySelectorAll(".pill").forEach(pill => {
        const active = pill === button;
        pill.classList.toggle("active", active);
        pill.setAttribute("aria-pressed", String(active));
      });
      render();
    });
    document.getElementById("reset-filters").addEventListener("click", () => {
      selectedPeriod = "all";
      monthFilters.querySelectorAll("input").forEach(input => {
        input.checked = true;
      });
      updateMonthMenuSummary();
      monthMenu.open = false;
      selectedUnit = "all";
      document.querySelectorAll(".pill").forEach(pill => {
        const active = pill.dataset.unit === "all";
        pill.classList.toggle("active", active);
        pill.setAttribute("aria-pressed", String(active));
      });
      render();
    });
    document.querySelectorAll(".pill").forEach(pill =>
      pill.setAttribute("aria-pressed", String(pill.dataset.unit === "all"))
    );
    render();
  </script>
</body>
</html>
"""


def generate_report() -> None:
    data = process_workbook()
    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    if not LOGO_FILE.is_file():
        raise FileNotFoundError(f"No se encontró el logo: {LOGO_FILE}")
    logo_data_uri = (
        "data:image/png;base64,"
        + base64.b64encode(LOGO_FILE.read_bytes()).decode("ascii")
    )
    serialized_data = json.dumps(
        data, ensure_ascii=False, allow_nan=False, separators=(",", ":")
    ).replace("<", "\\u003c")
    html = (
        HTML_TEMPLATE.replace("__DASHBOARD_DATA__", serialized_data)
        .replace("__LOGO_DATA_URI__", logo_data_uri)
    )
    OUTPUT_FILE.write_text(html, encoding="utf-8")
    print(f"Dashboard generado: {OUTPUT_FILE}")
    print(f"Meses activos incluidos: {', '.join(month['name'] for month in data['months'])}")


if __name__ == "__main__":
    generate_report()
