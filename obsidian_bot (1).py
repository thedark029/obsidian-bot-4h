# ==============================================================================
# OBSIDIAN TREND 4H V1.1 — BOT CUANTITATIVO MULTI-ACTIVO (BITGET V2 + TELEGRAM + EXCEL)
# Autor: Sebastián Mirabal | Arquitectura: Orion
# Sincronizado 1:1 con Pine Script v6 (⚡ Obsidian [V1.1])
# ==============================================================================

import os
import json
import time
import math
import requests
import pandas as pd
from datetime import datetime, timezone, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL DEL SISTEMA (OBSIDIAN V1.1)
# ==============================================================================
VERSION = "OBSIDIAN 4H V1.1"
MOTOR_ID = "obsidian_4h_v11"
USER_AGENT = "ObsidianBot-PineClone/1.1"

# Secretos dedicados para no chocar con D-Scalp (fallback a nombres genéricos si corre en repo propio)
TELEGRAM_TOKEN = (
    os.getenv("OBSIDIAN_TELEGRAM_TOKEN")
    or os.getenv("TELEGRAM_TOKEN")
    or os.getenv("BOT_TOKEN")
    or ""
).strip()
TELEGRAM_CHAT_ID = (
    os.getenv("OBSIDIAN_CHAT_ID")
    or os.getenv("TELEGRAM_CHAT_ID")
    or os.getenv("CHAT_ID")
    or ""
).strip()

BITGET_CANDLES_URL = "https://api.bitget.com/api/v2/mix/market/candles"
PRODUCT_TYPE = "USDT-FUTURES"
GRANULARITY = "4H"
CANDLE_MS = 4 * 3_600_000  # 4 horas en ms

# Ordenados por prioridad de liquidez (desempate determinista para MAX_POSICIONES_SIMULTANEAS)
SYMBOLS = [
    "BTCUSDT",
    "ETHUSDT",
    "BNBUSDT",
    "XRPUSDT",
    "SOLUSDT",
    "XAGUSDT",
    "XAUTUSDT",
    "ZECUSDT",
]
METALES_4H_FUNDING = {"XAUTUSDT", "XAGUSDT", "XAUUSDT"}

# Parámetros de Riesgo, Cartera y Fricciones Reales Bitget (UTC-4 Venezuela)
TZ_UTC4 = timezone(timedelta(hours=-4))
# Arranque limpio: 09/12/2026 20:00:00 UTC-4 (evita importar trades viejos al iniciar el bot)
TS_INICIO_OBSIDIAN_MS = 1796860800000
VENTANA_CIERRE_VALIDO_MS = 12 * 3_600_000  # Tolerancia 12h (3 velas 4H) para cierres nuevos

CAPITAL_INICIAL = 100.0
RIESGO_PCT = 1.0  # Forward-test conservador: 1.0% fijo ($1.00 por operación)
RIESGO_USD = CAPITAL_INICIAL * (RIESGO_PCT / 100.0)
MAX_APALANCAMIENTO = 3.0

COMISION_RT = 0.0012      # 0.06% Taker entrada + 0.06% Taker salida = 0.12% RT
SLIPPAGE_RT = 0.0004      # 0.02% por lado (conservador)
FUNDING_EST_CICLO = 0.0001  # 0.01% promedio por ciclo (4h metales / 8h criptos)

MAX_POSICIONES_SIMULTANEAS = 2
MAX_DD_KILL_SWITCH_R = 18.0  # Kill Switch hard-coded (umbral de auditoría cuantitativa)
STALE_DATA_MAX_MS = 2 * CANDLE_MS  # Alerta si el feed de Bitget lleva > 8h congelado

# Parámetros Técnicos (Idénticos 1:1 a Obsidian_Trend_4H_V1.1.txt en Pine Script v6)
DON_ENTRY_LEN = 20
DON_EXIT_LEN = 10
EMA_FILTRO_LEN = 50
ATR_LEN = 14
ATR_SL_MULT = 2.0
PISO_SL_PCT = 0.0060  # 0.60% piso mínimo anti-comisión

# Horario de reportes de panel en Telegram (las alertas de entrada/salida corren 24/7)
HORAS_REPORTE_PANEL_UTC4 = {8, 12, 16, 20}
HORA_CIERRE_DIARIO_UTC4 = 20

# Archivos de Persistencia (independientes de D-Scalp para correr en paralelo sin colisiones)
ESTADO_FILE = "estado_obsidian.json"
CSV_FILE = "bitacora_obsidian.csv"
XLSX_FILE = "Bitacora_Obsidian_4H.xlsx"

CSV_COLUMNS = [
    "UID",
    "ID_Trade",
    "Mes",
    "Fecha_Entrada",
    "Fecha_Salida",
    "TS_Entrada_MS",
    "TS_Salida_MS",
    "Duracion_Horas",
    "Ticker",
    "Direccion",
    "Entrada",
    "Salida",
    "SL_Inicial",
    "Distancia_SL_%",
    "Lotaje",
    "Valor_Nocional",
    "Resultado",
    "PnL_Bruto",
    "Comision_USDT",
    "Funding_USDT",
    "Slippage_USDT",
    "Costo_Total_R",
    "PnL_Neto",
    "R_Multiple",
    "Balance_USD",
]


# ==============================================================================
# 2. GESTIÓN DE ESTADO PERSISTENTE Y KILL SWITCH (IDEMPOTENCIA)
# ==============================================================================
def cargar_estado() -> dict:
    default_state = {
        "version": VERSION,
        "motor": MOTOR_ID,
        "ultimo_ts_evento": TS_INICIO_OBSIDIAN_MS,
        "ultimo_update_id": 0,
        "kill_switch_activo": False,
        "kill_switch_motivo": "",
        "fallos_feed_consecutivos": 0,
        "ultima_hora_reporte": "",
        "ultimo_cierre_diario": "",
    }
    if not os.path.exists(ESTADO_FILE):
        return default_state
    try:
        with open(ESTADO_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        for k, v in default_state.items():
            data.setdefault(k, v)
        data["version"] = VERSION
        data["motor"] = MOTOR_ID
        data["ultimo_ts_evento"] = max(int(float(data.get("ultimo_ts_evento", 0))), TS_INICIO_OBSIDIAN_MS)
        return data
    except (json.JSONDecodeError, OSError, ValueError) as exc:
        print(f"[WARN] Error leyendo {ESTADO_FILE}: {exc}. Usando estado limpio.")
        return default_state


def guardar_estado(estado: dict) -> None:
    estado["version"] = VERSION
    estado["motor"] = MOTOR_ID
    with open(ESTADO_FILE, "w", encoding="utf-8") as f:
        json.dump(estado, f, indent=2, ensure_ascii=False)


# ==============================================================================
# 3. DESCARGA DE VELAS BITGET V2 E INDICADORES (PARIDAD EXACTA PINE SCRIPT v6)
# ==============================================================================
def descargar_velas_bitget(symbol: str, granularity: str = GRANULARITY, limit: int = 300) -> pd.DataFrame:
    headers = {"User-Agent": USER_AGENT}
    params = {
        "symbol": symbol,
        "productType": PRODUCT_TYPE,
        "granularity": granularity,
        "limit": str(limit),
    }
    for intento in range(3):
        try:
            resp = requests.get(BITGET_CANDLES_URL, params=params, headers=headers, timeout=15)
            if resp.status_code == 429:
                time.sleep(1.5 * (intento + 1))
                continue
            resp.raise_for_status()
            payload = resp.json()
            if payload.get("code") != "00000" or not payload.get("data"):
                return pd.DataFrame()
            raw = payload["data"]
            df = pd.DataFrame(
                raw,
                columns=["ts", "open", "high", "low", "close", "vol_base", "vol_quote"],
            )
            df["ts"] = df["ts"].astype("int64")
            for col in ["open", "high", "low", "close", "vol_base"]:
                df[col] = df[col].astype(float)
            df = df.sort_values("ts").drop_duplicates("ts").reset_index(drop=True)
            return df
        except requests.RequestException as exc:
            print(f"[WARN] Bitget HTTP {symbol} ({granularity}) intento {intento+1}: {exc}")
            time.sleep(1.0)
    return pd.DataFrame()


def pine_ema(series: pd.Series, length: int) -> pd.Series:
    """Réplica exacta de ta.ema() de Pine Script v6."""
    vals = series.tolist()
    n = len(vals)
    out = [math.nan] * n
    alpha = 2.0 / (length + 1.0)
    valid_buf = []
    prev = math.nan
    for i, v in enumerate(vals):
        if v is None or math.isnan(v):
            continue
        if math.isnan(prev):
            valid_buf.append(v)
            if len(valid_buf) == length:
                prev = sum(valid_buf) / length
                out[i] = prev
        else:
            prev = alpha * v + (1.0 - alpha) * prev
            out[i] = prev
    return pd.Series(out, index=series.index)


def pine_rma(series: pd.Series, length: int) -> pd.Series:
    """Réplica exacta de ta.rma() de Pine Script v6."""
    vals = series.tolist()
    n = len(vals)
    out = [math.nan] * n
    alpha = 1.0 / length
    valid_buf = []
    prev = math.nan
    for i, v in enumerate(vals):
        if v is None or math.isnan(v):
            continue
        if math.isnan(prev):
            valid_buf.append(v)
            if len(valid_buf) == length:
                prev = sum(valid_buf) / length
                out[i] = prev
        else:
            prev = alpha * v + (1.0 - alpha) * prev
            out[i] = prev
    return pd.Series(out, index=series.index)


def calcular_atr(df: pd.DataFrame, length: int = ATR_LEN) -> pd.Series:
    """Réplica exacta de ta.atr(length) en Pine Script v6."""
    high = df["high"]
    low = df["low"]
    prev_close = df["close"].shift(1)
    tr = pd.concat(
        [high - low, (high - prev_close).abs(), (low - prev_close).abs()],
        axis=1,
    ).max(axis=1)
    return pine_rma(tr, length)


def formatear_precio(symbol: str, val: float) -> str:
    if symbol in ("XRPUSDT", "ADAUSDT", "SUIUSDT"):
        return f"{val:.4f}"
    if symbol in ("XAGUSDT", "SOLUSDT", "BNBUSDT", "ZECUSDT"):
        return f"{val:.2f}"
    return f"{val:.1f}"


# ==============================================================================
# 4. SIMULACIÓN DETERMINISTA POR ACTIVO (VELAS CERRADAS 4H)
# ==============================================================================
def simular_activo(symbol: str) -> dict:
    # 300 velas 4H = 50 días -> calentamiento holgado de EMA50 + ATR14 + Donchian 20/10
    df = descargar_velas_bitget(symbol, GRANULARITY, limit=300)

    if df.empty or len(df) < 70:
        print(f"[WARN] Datos incompletos Bitget 4H para {symbol} (velas={len(df)}).")
        return {"symbol": symbol, "cerrados": [], "en_op": None, "eventos": [], "hud": {}, "stale": True}

    now_ms = int(time.time() * 1000)
    # Descartar vela 4H en formación (paridad exacta con barstate.isconfirmed)
    df = df[df["ts"] + CANDLE_MS <= now_ms].reset_index(drop=True)

    if len(df) < 60:
        return {"symbol": symbol, "cerrados": [], "en_op": None, "eventos": [], "hud": {}, "stale": True}

    ultimo_cierre_ms = int(df["ts"].iloc[-1]) + CANDLE_MS
    es_stale = (now_ms - ultimo_cierre_ms) > STALE_DATA_MAX_MS

    df["ema_macro"] = pine_ema(df["close"], EMA_FILTRO_LEN)
    df["atr"] = calcular_atr(df, ATR_LEN)
    df["don_hi_ent"] = df["high"].rolling(DON_ENTRY_LEN).max().shift(1)
    df["don_lo_ent"] = df["low"].rolling(DON_ENTRY_LEN).min().shift(1)
    df["don_hi_ex"] = df["high"].rolling(DON_EXIT_LEN).max().shift(1)
    df["don_lo_ex"] = df["low"].rolling(DON_EXIT_LEN).min().shift(1)

    pos_dir = 0
    entry_price = 0.0
    sl_duro = 0.0
    lotaje_op = 0.0
    ts_entrada_ms = 0

    cerrados = []
    eventos = []
    hud_info = {}

    for i in range(EMA_FILTRO_LEN, len(df)):
        row = df.iloc[i]
        ts_open = int(row["ts"])
        ts_close = ts_open + CANDLE_MS

        c_high = float(row["high"])
        c_low = float(row["low"])
        c_close = float(row["close"])
        ema_macro = float(row["ema_macro"])
        atr_val = float(row["atr"])
        don_hi_ent = float(row["don_hi_ent"])
        don_lo_ent = float(row["don_lo_ent"])
        don_hi_ex = float(row["don_hi_ex"])
        don_lo_ex = float(row["don_lo_ex"])

        if any(math.isnan(x) for x in [ema_macro, atr_val, don_hi_ent, don_lo_ent, don_hi_ex, don_lo_ex]):
            continue

        dist_sl = max(atr_val * ATR_SL_MULT, c_close * PISO_SL_PCT)
        qty_raw = RIESGO_USD / dist_sl if dist_sl > 0 else 0.0
        max_qty = (CAPITAL_INICIAL * MAX_APALANCAMIENTO) / c_close if c_close > 0 else 0.0
        qty_op = min(qty_raw, max_qty)

        # 1. Gestión de posición abierta (primero SL intravela conservador, luego Trailing al cierre)
        if pos_dir == 1:
            if c_low <= sl_duro:
                uid = f"{symbol}_{ts_entrada_ms}"
                reg = construir_registro_trade(
                    uid, symbol, "LONG", ts_entrada_ms, ts_close,
                    entry_price, sl_duro, sl_duro, lotaje_op, "SL ATR"
                )
                cerrados.append(reg)
                eventos.append({
                    "uid": uid,
                    "ts_evento": ts_close,
                    "symbol": symbol,
                    "tipo": "SL ATR",
                    "evento_txt": "🛑 STOP LOSS DURO (ATR)",
                    "entrada": entry_price,
                    "salida": sl_duro,
                    "pnl_bruto": reg["PnL_Bruto"],
                    "pnl_neto": reg["PnL_Neto"],
                    "r_mult": reg["R_Multiple"],
                    "costo_r": reg["Costo_Total_R"],
                    "dur_h": reg["Duracion_Horas"],
                })
                pos_dir = 0
            elif c_close < don_lo_ex:
                uid = f"{symbol}_{ts_entrada_ms}"
                res_lbl = "Trail +" if c_close >= entry_price else "Trail -"
                reg = construir_registro_trade(
                    uid, symbol, "LONG", ts_entrada_ms, ts_close,
                    entry_price, c_close, sl_duro, lotaje_op, res_lbl
                )
                cerrados.append(reg)
                eventos.append({
                    "uid": uid,
                    "ts_evento": ts_close,
                    "symbol": symbol,
                    "tipo": res_lbl,
                    "evento_txt": "📉 SALIDA TRAILING OBSIDIAN" if res_lbl == "Trail -" else "🏆 SALIDA TRAILING OBSIDIAN (+)",
                    "entrada": entry_price,
                    "salida": c_close,
                    "pnl_bruto": reg["PnL_Bruto"],
                    "pnl_neto": reg["PnL_Neto"],
                    "r_mult": reg["R_Multiple"],
                    "costo_r": reg["Costo_Total_R"],
                    "dur_h": reg["Duracion_Horas"],
                })
                pos_dir = 0

        elif pos_dir == -1:
            if c_high >= sl_duro:
                uid = f"{symbol}_{ts_entrada_ms}"
                reg = construir_registro_trade(
                    uid, symbol, "SHORT", ts_entrada_ms, ts_close,
                    entry_price, sl_duro, sl_duro, lotaje_op, "SL ATR"
                )
                cerrados.append(reg)
                eventos.append({
                    "uid": uid,
                    "ts_evento": ts_close,
                    "symbol": symbol,
                    "tipo": "SL ATR",
                    "evento_txt": "🛑 STOP LOSS DURO (ATR)",
                    "entrada": entry_price,
                    "salida": sl_duro,
                    "pnl_bruto": reg["PnL_Bruto"],
                    "pnl_neto": reg["PnL_Neto"],
                    "r_mult": reg["R_Multiple"],
                    "costo_r": reg["Costo_Total_R"],
                    "dur_h": reg["Duracion_Horas"],
                })
                pos_dir = 0
            elif c_close > don_hi_ex:
                uid = f"{symbol}_{ts_entrada_ms}"
                res_lbl = "Trail +" if c_close <= entry_price else "Trail -"
                reg = construir_registro_trade(
                    uid, symbol, "SHORT", ts_entrada_ms, ts_close,
                    entry_price, c_close, sl_duro, lotaje_op, res_lbl
                )
                cerrados.append(reg)
                eventos.append({
                    "uid": uid,
                    "ts_evento": ts_close,
                    "symbol": symbol,
                    "tipo": res_lbl,
                    "evento_txt": "📈 SALIDA TRAILING OBSIDIAN" if res_lbl == "Trail -" else "🏆 SALIDA TRAILING OBSIDIAN (+)",
                    "entrada": entry_price,
                    "salida": c_close,
                    "pnl_bruto": reg["PnL_Bruto"],
                    "pnl_neto": reg["PnL_Neto"],
                    "r_mult": reg["R_Multiple"],
                    "costo_r": reg["Costo_Total_R"],
                    "dur_h": reg["Duracion_Horas"],
                })
                pos_dir = 0

        # 2. Evaluación de nueva entrada (solo a partir del arranque limpio TS_INICIO_OBSIDIAN_MS)
        if ts_open >= TS_INICIO_OBSIDIAN_MS and pos_dir == 0 and qty_op > 0:
            if c_close > don_hi_ent and c_close > ema_macro:
                pos_dir = 1
                entry_price = c_close
                sl_duro = max(c_close - dist_sl, 1e-8)
                lotaje_op = qty_op
                ts_entrada_ms = ts_open
                uid = f"{symbol}_{ts_entrada_ms}"
                eventos.append({
                    "uid": uid,
                    "ts_evento": ts_close,
                    "symbol": symbol,
                    "tipo": "ENTRY",
                    "evento_txt": (
                        f"🟢 NUEVA SEÑAL LONG | SL: {formatear_precio(symbol, sl_duro)} | "
                        f"Trail: {formatear_precio(symbol, don_lo_ex)} | Lotaje: {lotaje_op:.3f}"
                    ),
                    "entrada": entry_price,
                    "salida": entry_price,
                    "pnl_bruto": 0.0,
                    "pnl_neto": 0.0,
                    "r_mult": 0.0,
                    "costo_r": 0.0,
                    "dur_h": 0.0,
                })
            elif c_close < don_lo_ent and c_close < ema_macro:
                pos_dir = -1
                entry_price = c_close
                sl_duro = c_close + dist_sl
                lotaje_op = qty_op
                ts_entrada_ms = ts_open
                uid = f"{symbol}_{ts_entrada_ms}"
                eventos.append({
                    "uid": uid,
                    "ts_evento": ts_close,
                    "symbol": symbol,
                    "tipo": "ENTRY",
                    "evento_txt": (
                        f"🔴 NUEVA SEÑAL SHORT | SL: {formatear_precio(symbol, sl_duro)} | "
                        f"Trail: {formatear_precio(symbol, don_hi_ex)} | Lotaje: {lotaje_op:.3f}"
                    ),
                    "entrada": entry_price,
                    "salida": entry_price,
                    "pnl_bruto": 0.0,
                    "pnl_neto": 0.0,
                    "r_mult": 0.0,
                    "costo_r": 0.0,
                    "dur_h": 0.0,
                })

        # Actualizar HUD de la última vela 4H cerrada
        hud_info = {
            "symbol": symbol,
            "precio": c_close,
            "sesgo": "ALCISTA" if c_close > ema_macro else "BAJISTA",
            "sl_pct": (dist_sl / c_close) * 100.0 if c_close > 0 else 0.0,
            "don_hi_ent": don_hi_ent,
            "don_lo_ent": don_lo_ent,
            "don_hi_ex": don_hi_ex,
            "don_lo_ex": don_lo_ex,
            "pos_dir": pos_dir,
            "entry_price": entry_price,
            "sl_duro": sl_duro,
            "lotaje": lotaje_op if pos_dir != 0 else qty_op,
        }

    en_op = None
    if pos_dir != 0:
        pnl_vivo = (
            (hud_info["precio"] - entry_price) * lotaje_op
            if pos_dir == 1
            else (entry_price - hud_info["precio"]) * lotaje_op
        )
        en_op = {
            "uid": f"{symbol}_{ts_entrada_ms}",
            "symbol": symbol,
            "direccion": "LONG" if pos_dir == 1 else "SHORT",
            "ts_entrada_ms": ts_entrada_ms,
            "entrada": entry_price,
            "sl_duro": sl_duro,
            "trail": hud_info["don_lo_ex"] if pos_dir == 1 else hud_info["don_hi_ex"],
            "lotaje": lotaje_op,
            "pnl_vivo": round(pnl_vivo, 2),
            "r_vivo": round(pnl_vivo / RIESGO_USD, 2) if RIESGO_USD > 0 else 0.0,
        }

    return {
        "symbol": symbol,
        "cerrados": cerrados,
        "en_op": en_op,
        "eventos": eventos,
        "hud": hud_info,
        "stale": es_stale,
    }


def construir_registro_trade(
    uid: str,
    symbol: str,
    direccion: str,
    ts_in: int,
    ts_out: int,
    entrada: float,
    salida: float,
    sl_ini: float,
    lotaje: float,
    resultado: str,
) -> dict:
    dt_in = datetime.fromtimestamp(ts_in / 1000.0, tz=TZ_UTC4)
    dt_out = datetime.fromtimestamp(ts_out / 1000.0, tz=TZ_UTC4)
    dur_horas = max(4.0, round((ts_out - ts_in) / 3_600_000.0, 1))
    dist_sl_pct = round(abs(entrada - sl_ini) / entrada, 5) if entrada > 0 else 0.0
    valor_nocional = round(lotaje * entrada, 2)

    pnl_bruto = (salida - entrada) * lotaje if direccion == "LONG" else (entrada - salida) * lotaje
    pnl_bruto = round(pnl_bruto, 2)

    comision = round(valor_nocional * COMISION_RT, 2)
    slippage = round(valor_nocional * SLIPPAGE_RT, 2)
    intervalo_funding_h = 4.0 if symbol in METALES_4H_FUNDING else 8.0
    ciclos_funding = int(dur_horas // intervalo_funding_h)
    funding = round(valor_nocional * FUNDING_EST_CICLO * ciclos_funding, 2)

    costo_total = comision + funding + slippage
    costo_total_r = round(costo_total / RIESGO_USD, 3) if RIESGO_USD > 0 else 0.0
    pnl_neto = round(pnl_bruto - costo_total, 2)
    r_mult = round(pnl_neto / RIESGO_USD, 2) if RIESGO_USD > 0 else 0.0

    return {
        "UID": uid,
        "ID_Trade": "",
        "Mes": dt_out.strftime("%Y-%m"),
        "Fecha_Entrada": dt_in.strftime("%d/%m %H:%M"),
        "Fecha_Salida": dt_out.strftime("%d/%m %H:%M"),
        "TS_Entrada_MS": int(ts_in),
        "TS_Salida_MS": int(ts_out),
        "Duracion_Horas": dur_horas,
        "Ticker": symbol,
        "Direccion": direccion,
        "Entrada": round(entrada, 6),
        "Salida": round(salida, 6),
        "SL_Inicial": round(sl_ini, 6),
        "Distancia_SL_%": dist_sl_pct,
        "Lotaje": round(lotaje, 3),
        "Valor_Nocional": valor_nocional,
        "Resultado": resultado,
        "PnL_Bruto": pnl_bruto,
        "Comision_USDT": comision,
        "Funding_USDT": funding,
        "Slippage_USDT": slippage,
        "Costo_Total_R": costo_total_r,
        "PnL_Neto": pnl_neto,
        "R_Multiple": r_mult,
        "Balance_USD": 0.0,
    }


# ==============================================================================
# 5. MOTOR DE CARTERA OBSIDIAN (LÍNEA TEMPORAL CAUSAL + KILL SWITCH)
# ==============================================================================
def cargar_csv_historico() -> pd.DataFrame:
    if not os.path.exists(CSV_FILE):
        return pd.DataFrame(columns=CSV_COLUMNS)
    try:
        df = pd.read_csv(CSV_FILE)
        for col in CSV_COLUMNS:
            if col not in df.columns:
                df[col] = 0 if "TS_" in col else ""
        return df[CSV_COLUMNS].copy()
    except Exception as exc:
        print(f"[WARN] Error leyendo {CSV_FILE}: {exc}")
        return pd.DataFrame(columns=CSV_COLUMNS)


def aplicar_filtros_cartera(
    df_hist: pd.DataFrame,
    nuevos_cerrados: list,
    ops_abiertas: list,
    kill_switch_activo: bool,
) -> tuple:
    """
    Motor causal unificado:
    Procesa cerrados + abiertos en una sola línea de tiempo (ts_entrada, prioridad SYMBOLS)
    aplicando MAX_POSICIONES_SIMULTANEAS = 2 y respetando el Kill Switch si está activo.
    """
    prio_map = {sym: idx for idx, sym in enumerate(SYMBOLS)}
    cerrados_map = {}

    if not df_hist.empty:
        for _, r in df_hist.iterrows():
            uid = str(r["UID"]).strip()
            if uid and uid.lower() != "nan":
                cerrados_map[uid] = r.to_dict()

    for t in nuevos_cerrados:
        uid = str(t["UID"]).strip()
        if uid and uid not in cerrados_map:
            cerrados_map[uid] = t

    candidatos = []
    for t in cerrados_map.values():
        candidatos.append({
            "kind": "closed",
            "uid": str(t["UID"]),
            "symbol": str(t["Ticker"]),
            "ts_in": int(float(t["TS_Entrada_MS"])),
            "ts_out": int(float(t["TS_Salida_MS"])),
            "payload": t,
        })

    if not kill_switch_activo:
        for op in ops_abiertas:
            uid = str(op["uid"])
            if uid not in cerrados_map:
                candidatos.append({
                    "kind": "open",
                    "uid": uid,
                    "symbol": str(op["symbol"]),
                    "ts_in": int(float(op["ts_entrada_ms"])),
                    "ts_out": math.inf,
                    "payload": op,
                })

    candidatos.sort(key=lambda x: (x["ts_in"], prio_map.get(x["symbol"], 99)))

    aceptados = []
    for cand in candidatos:
        ts_in = cand["ts_in"]
        vivas_en_ts_in = sum(1 for a in aceptados if a["ts_out"] > ts_in)
        if vivas_en_ts_in >= MAX_POSICIONES_SIMULTANEAS:
            continue
        aceptados.append(cand)

    validos_cerrados = [a["payload"] for a in aceptados if a["kind"] == "closed"]
    abiertos_validos = [a["payload"] for a in aceptados if a["kind"] == "open"]
    uids_validos = {a["uid"] for a in aceptados}

    validos_cerrados.sort(key=lambda x: (int(float(x["TS_Salida_MS"])), int(float(x["TS_Entrada_MS"]))))

    balance = CAPITAL_INICIAL
    pico = CAPITAL_INICIAL
    max_dd_usd = 0.0
    for idx, t in enumerate(validos_cerrados, start=1):
        t["ID_Trade"] = f"#{idx:03d}"
        balance = round(balance + float(t["PnL_Neto"]), 2)
        t["Balance_USD"] = balance
        pico = max(pico, balance)
        max_dd_usd = max(max_dd_usd, pico - balance)

    dd_actual_usd = max(0.0, pico - balance)
    dd_actual_r = round(dd_actual_usd / RIESGO_USD, 2) if RIESGO_USD > 0 else 0.0

    df_final = (
        pd.DataFrame(validos_cerrados, columns=CSV_COLUMNS)
        if validos_cerrados
        else pd.DataFrame(columns=CSV_COLUMNS)
    )

    return df_final, uids_validos, abiertos_validos, dd_actual_r, round(max_dd_usd, 2)


# ==============================================================================
# 6. GENERACIÓN DE BITÁCORA EXCEL + DASHBOARD CUANTITATIVO (Bitacora_Obsidian_4H.xlsx)
# ==============================================================================
def _metricas_grupo(sub: pd.DataFrame) -> tuple:
    n = len(sub)
    if n == 0:
        return 0, 0, 0, 0.0, 0.0, 0.0, 0.0, 0.0
    gan = int((sub["PnL_Neto"].astype(float) > 0).sum())
    perd = n - gan
    wr = gan / n
    pnl_b = round(float(sub["PnL_Bruto"].sum()), 2)
    costos = round(
        float(sub["Comision_USDT"].sum() + sub["Funding_USDT"].sum() + sub["Slippage_USDT"].sum()),
        2,
    )
    pnl_n = round(float(sub["PnL_Neto"].sum()), 2)
    exp_r = round(float(sub["R_Multiple"].mean()), 2)
    return n, gan, perd, wr, pnl_b, costos, pnl_n, exp_r


def generar_excel_bitacora(df: pd.DataFrame) -> None:
    wb = Workbook()

    # --------------------------------------------------------------------------
    # HOJA 1: Bitacora_Obsidian
    # --------------------------------------------------------------------------
    ws = wb.active
    ws.title = "Bitacora_Obsidian"
    ws.freeze_panes = "A6"

    n_ops = len(df)
    if n_ops > 0:
        wins = df[df["PnL_Neto"].astype(float) > 0]
        wr_pct = (len(wins) / n_ops) * 100.0
        pnl_bruto = float(df["PnL_Bruto"].sum())
        costos_tot = float(df["Comision_USDT"].sum() + df["Funding_USDT"].sum() + df["Slippage_USDT"].sum())
        costo_med_r = float(df["Costo_Total_R"].mean())
        pnl_neto = float(df["PnL_Neto"].sum())
        bal_real = float(df["Balance_USD"].iloc[-1])
        exp_r = float(df["R_Multiple"].mean())
        gan_neta = float(df[df["PnL_Neto"] > 0]["PnL_Neto"].sum())
        perd_neta = abs(float(df[df["PnL_Neto"] < 0]["PnL_Neto"].sum()))
        pf_txt = f"{(gan_neta / perd_neta):.2f}" if perd_neta > 0 else ("∞" if gan_neta > 0 else "0.00")

        curva = [CAPITAL_INICIAL] + df["Balance_USD"].tolist()
        pico = CAPITAL_INICIAL
        max_dd = 0.0
        for b in curva:
            pico = max(pico, float(b))
            max_dd = max(max_dd, pico - float(b))
    else:
        wr_pct = pnl_bruto = costos_tot = costo_med_r = pnl_neto = exp_r = max_dd = 0.0
        bal_real = CAPITAL_INICIAL
        pf_txt = "0.00"

    fill_banner = PatternFill("solid", fgColor="111827")
    fill_kpi = PatternFill("solid", fgColor="1F2937")
    fill_header = PatternFill("solid", fgColor="0F172A")
    fill_subhdr = PatternFill("solid", fgColor="1E293B")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_total = PatternFill("solid", fgColor="E2E8F0")

    font_banner = Font(bold=True, size=11, color="FFFFFF")
    font_kpi_lbl = Font(bold=True, size=9, color="9CA3AF")
    font_kpi_val = Font(bold=True, size=10, color="38BDF8")
    font_header = Font(bold=True, size=10, color="FFFFFF")
    font_data = Font(size=10, color="111827")
    font_muted = Font(size=10, color="64748B")
    font_bold = Font(bold=True, size=10, color="0F172A")

    fill_win = PatternFill("solid", fgColor="D1FAE5")
    font_win = Font(bold=True, size=10, color="065F46")
    fill_warn = PatternFill("solid", fgColor="FEF3C7")
    font_warn = Font(bold=True, size=10, color="92400E")
    fill_sl = PatternFill("solid", fgColor="FEE2E2")
    font_sl = Font(bold=True, size=10, color="991B1B")

    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    kpi_border = Border(
        left=Side(style="thin", color="374151"),
        right=Side(style="thin", color="374151"),
        top=Side(style="thin", color="374151"),
        bottom=Side(style="thin", color="374151"),
    )

    export_cols = [c for c in CSV_COLUMNS if c not in ("UID", "TS_Entrada_MS", "TS_Salida_MS")]
    n_cols = len(export_cols)  # 22 columnas (A..V)

    ws.merge_cells("A1:V1")
    ws.cell(1, 1, f"⚡ {VERSION} — BITÁCORA CUANTITATIVA Y AUDITORÍA DE COSTOS (COMISIÓN + FUNDING + SLIPPAGE)")
    for col_i in range(1, n_cols + 1):
        c = ws.cell(1, col_i)
        c.fill = fill_banner
        c.font = font_banner
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for r_i in range(2, 5):
        for col_i in range(1, n_cols + 1):
            c = ws.cell(r_i, col_i)
            c.fill = fill_kpi
            c.border = kpi_border
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    merges_kpi = [
        "A2:B2", "C2:D2", "E2:F2", "G2:H2", "I2:J2", "K2:L2", "M2:N2", "O2:P2", "Q2:S2", "T2:V2",
        "A3:B3", "C3:D3", "E3:F3", "G3:H3", "I3:J3", "K3:L3", "M3:O3", "P3:V3",
        "A4:E4", "F4:J4", "K4:P4", "Q4:V4",
    ]
    for rng in merges_kpi:
        ws.merge_cells(rng)

    kpis = [
        (2, 1, "Capital Inicial:", True), (2, 3, f"${CAPITAL_INICIAL:.2f}", False),
        (2, 5, "Balance Neto Real:", True), (2, 7, f"${bal_real:.2f}", False),
        (2, 9, "Win Rate Neto (%):", True), (2, 11, f"{wr_pct:.1f}% ({n_ops} ops)", False),
        (2, 13, "Expectativa Neta (R):", True), (2, 15, f"{exp_r:+.2f}R", False),
        (2, 17, "Profit Factor Neto:", True), (2, 20, pf_txt, False),
        (3, 1, "PnL Bruto Acum.:", True), (3, 3, f"{pnl_bruto:+.2f} USDT", False),
        (3, 5, "Costos Totales:", True), (3, 7, f"-${costos_tot:.2f} USDT", False),
        (3, 9, "PnL Neto Real:", True), (3, 11, f"{pnl_neto:+.2f} USDT", False),
        (3, 13, "Max Drawdown ($):", True), (3, 16, f"-${max_dd:.2f} USD ({max_dd / RIESGO_USD:.1f}R)", False),
        (4, 1, "Costo Medio / Op (Meta <= 0.13R):", True), (4, 6, f"{costo_med_r:.3f}R", False),
        (4, 11, "Meta Forward-Test: 60–80 ops | PF >= 1.10 | DD <= 18R", True),
        (4, 17, "Motor: Donchian 20/10 + EMA50 | Máx 2 Pos.", True),
    ]
    for r_i, c_i, texto, es_lbl in kpis:
        cell = ws.cell(r_i, c_i, texto)
        cell.font = font_kpi_lbl if es_lbl else font_kpi_val

    for c_idx, col_name in enumerate(export_cols, start=1):
        cell = ws.cell(5, c_idx, col_name)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    ws.auto_filter.ref = f"A5:V{max(5, 5 + n_ops)}"

    if n_ops > 0:
        for r_idx, (_, row) in enumerate(df.iterrows(), start=6):
            res_str = str(row["Resultado"])
            ticker_str = str(row["Ticker"])
            es_par_fila = (r_idx % 2 == 0)
            precio_fmt = (
                "0.0000" if ticker_str in ("XRPUSDT", "ADAUSDT", "SUIUSDT")
                else ("0.00" if ticker_str in ("XAGUSDT", "SOLUSDT", "BNBUSDT", "ZECUSDT") else "0.0")
            )

            for c_idx, col_name in enumerate(export_cols, start=1):
                val = row[col_name]
                cell = ws.cell(r_idx, c_idx, val)
                cell.border = thin_border
                cell.font = font_data
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if es_par_fila:
                    cell.fill = fill_zebra

                if col_name == "Duracion_Horas":
                    cell.number_format = '0.0" h"'
                elif col_name in ("Entrada", "Salida", "SL_Inicial"):
                    cell.number_format = precio_fmt
                elif col_name == "Distancia_SL_%":
                    cell.number_format = "0.00%"
                elif col_name == "Lotaje":
                    cell.number_format = "0.000"
                elif col_name in ("Valor_Nocional", "Comision_USDT", "Funding_USDT", "Slippage_USDT", "Balance_USD"):
                    cell.number_format = "$#,##0.00"
                elif col_name == "Costo_Total_R":
                    cell.number_format = '0.000"R"'
                elif col_name in ("PnL_Bruto", "PnL_Neto"):
                    cell.number_format = "+$#,##0.00;-$#,##0.00;$0.00"
                elif col_name == "R_Multiple":
                    cell.number_format = '+0.00"R";-0.00"R";0.00"R"'

                if col_name in ("Resultado", "PnL_Bruto", "PnL_Neto", "R_Multiple"):
                    if res_str == "Trail +":
                        cell.fill = fill_win
                        cell.font = font_win
                    elif res_str == "Trail -":
                        cell.fill = fill_warn
                        cell.font = font_warn
                    elif res_str == "SL ATR":
                        cell.fill = fill_sl
                        cell.font = font_sl

    for r_i, h in [(1, 24.0), (2, 20.0), (3, 20.0), (4, 20.0), (5, 22.0)]:
        ws.row_dimensions[r_i].height = h
    for r_idx in range(6, 6 + n_ops):
        ws.row_dimensions[r_idx].height = 19.0

    col_widths = {
        "A": 10.0, "B": 10.0, "C": 14.0, "D": 14.0, "E": 12.0, "F": 12.0,
        "G": 10.0, "H": 12.0, "I": 12.0, "J": 12.0, "K": 14.0, "L": 11.0,
        "M": 14.0, "N": 12.0, "O": 12.0, "P": 13.0, "Q": 13.0, "R": 13.0,
        "S": 13.0, "T": 12.0, "U": 12.0, "V": 14.0,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    # --------------------------------------------------------------------------
    # HOJA 2: Dashboard_Obsidian (Activos, Dirección, Mensual y Gráficas)
    # --------------------------------------------------------------------------
    wd = wb.create_sheet(title="Dashboard_Obsidian")
    wd.freeze_panes = "A3"

    wd.merge_cells("A1:I1")
    wd.cell(1, 1, f"📊 {VERSION} — DASHBOARD CUANTITATIVO (ACTIVOS, DIRECCIÓN, MENSUAL Y EQUITY)")
    for c_i in range(1, 10):
        cell = wd.cell(1, c_i)
        cell.fill = fill_banner
        cell.font = font_banner
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    wd.row_dimensions[1].height = 24.0
    wd.row_dimensions[2].height = 8.0

    # Bloque 1: Por Activo (Filas 3..13)
    wd.merge_cells("A3:I3")
    wd.cell(3, 1, "1. RENDIMIENTO NETO POR ACTIVO (POST COMISIÓN + FUNDING + SLIPPAGE)")
    for c_i in range(1, 10):
        c = wd.cell(3, c_i)
        c.fill = fill_subhdr
        c.font = font_header
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    wd.row_dimensions[3].height = 20.0

    dash_headers = ["Activo", "Ops", "Ganadas", "Perdidas", "Win Rate", "PnL Bruto", "Costos", "PnL Neto", "Exp. (R)"]
    for c_i, h_txt in enumerate(dash_headers, start=1):
        c = wd.cell(4, c_i, h_txt)
        c.fill = fill_header
        c.font = font_header
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border
    wd.row_dimensions[4].height = 21.0

    for idx, sym in enumerate(SYMBOLS, start=5):
        sub = df[df["Ticker"] == sym] if n_ops > 0 else df
        m_ops, m_gan, m_perd, m_wr, m_pb, m_cos, m_pn, m_er = _metricas_grupo(sub)
        vals = [sym, m_ops, m_gan, m_perd, m_wr, m_pb, m_cos, m_pn, m_er]
        es_par = (idx % 2 == 0)
        for c_i, v in enumerate(vals, start=1):
            cell = wd.cell(idx, c_i, v)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.font = font_muted if m_ops == 0 else (font_bold if c_i == 1 else font_data)
            if es_par:
                cell.fill = fill_zebra
            if c_i == 5:
                cell.number_format = "0.0%"
            elif c_i in (6, 8):
                cell.number_format = "+$#,##0.00;-$#,##0.00;$0.00"
            elif c_i == 7:
                cell.number_format = "$#,##0.00"
            elif c_i == 9:
                cell.number_format = '+0.00"R";-0.00"R";0.00"R"'
            if m_ops > 0 and c_i in (8, 9):
                if m_pn > 0:
                    cell.fill = fill_win
                    cell.font = font_win
                elif m_pn < 0:
                    cell.fill = fill_sl
                    cell.font = font_sl
        wd.row_dimensions[idx].height = 19.0

    t_ops, t_gan, t_perd, t_wr, t_pb, t_cos, t_pn, t_er = _metricas_grupo(df)
    for c_i, v in enumerate(["TOTAL", t_ops, t_gan, t_perd, t_wr, t_pb, t_cos, t_pn, t_er], start=1):
        cell = wd.cell(13, c_i, v)
        cell.border = thin_border
        cell.fill = fill_total
        cell.font = font_bold
        cell.alignment = Alignment(horizontal="center", vertical="center")
        if c_i == 5:
            cell.number_format = "0.0%"
        elif c_i in (6, 8):
            cell.number_format = "+$#,##0.00;-$#,##0.00;$0.00"
        elif c_i == 7:
            cell.number_format = "$#,##0.00"
        elif c_i == 9:
            cell.number_format = '+0.00"R";-0.00"R";0.00"R"'
        if t_ops > 0 and c_i in (8, 9):
            if t_pn > 0:
                cell.fill = fill_win
                cell.font = font_win
            elif t_pn < 0:
                cell.fill = fill_sl
                cell.font = font_sl
    wd.row_dimensions[13].height = 20.0
    wd.row_dimensions[14].height = 10.0

    # Bloque 2: LONG vs SHORT (Filas 15..18)
    wd.merge_cells("A15:I15")
    wd.cell(15, 1, "2. RENDIMIENTO POR DIRECCIÓN (LONG VS SHORT)")
    for c_i in range(1, 10):
        c = wd.cell(15, c_i)
        c.fill = fill_subhdr
        c.font = font_header
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    wd.row_dimensions[15].height = 20.0

    for c_i, h_txt in enumerate(["Dirección", "Ops", "Ganadas", "Perdidas", "Win Rate", "PnL Bruto", "Costos", "PnL Neto", "Exp. (R)"], start=1):
        c = wd.cell(16, c_i, h_txt)
        c.fill = fill_header
        c.font = font_header
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border
    wd.row_dimensions[16].height = 21.0

    for offset, d_lbl in enumerate(["LONG", "SHORT"], start=17):
        sub_d = df[df["Direccion"] == d_lbl] if n_ops > 0 else df
        d_ops, d_gan, d_perd, d_wr, d_pb, d_cos, d_pn, d_er = _metricas_grupo(sub_d)
        for c_i, v in enumerate([d_lbl, d_ops, d_gan, d_perd, d_wr, d_pb, d_cos, d_pn, d_er], start=1):
            cell = wd.cell(offset, c_i, v)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.font = font_muted if d_ops == 0 else (font_bold if c_i == 1 else font_data)
            if c_i == 5:
                cell.number_format = "0.0%"
            elif c_i in (6, 8):
                cell.number_format = "+$#,##0.00;-$#,##0.00;$0.00"
            elif c_i == 7:
                cell.number_format = "$#,##0.00"
            elif c_i == 9:
                cell.number_format = '+0.00"R";-0.00"R";0.00"R"'
            if d_ops > 0 and c_i in (8, 9):
                if d_pn > 0:
                    cell.fill = fill_win
                    cell.font = font_win
                elif d_pn < 0:
                    cell.fill = fill_sl
                    cell.font = font_sl
        wd.row_dimensions[offset].height = 19.0

    # Bloque 3: Resumen Mensual (Columnas N:S)
    wd.merge_cells("N3:S3")
    wd.cell(3, 14, "3. RESUMEN MENSUAL DE CARTERA")
    for c_i in range(14, 20):
        c = wd.cell(3, c_i)
        c.fill = fill_subhdr
        c.font = font_header
        c.alignment = Alignment(horizontal="center", vertical="center")

    for c_i, h_txt in enumerate(["Mes", "Ops", "Win Rate", "Costos", "PnL Neto", "Exp. (R)"], start=14):
        c = wd.cell(4, c_i, h_txt)
        c.fill = fill_header
        c.font = font_header
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    if n_ops > 0:
        meses_ord = sorted(df["Mes"].astype(str).unique().tolist())
        for idx_m, mes_str in enumerate(meses_ord, start=5):
            sub_m = df[df["Mes"].astype(str) == mes_str]
            m_ops, _, _, m_wr, _, m_cos, m_pn, m_er = _metricas_grupo(sub_m)
            for c_i, v in enumerate([mes_str, m_ops, m_wr, m_cos, m_pn, m_er], start=14):
                cell = wd.cell(idx_m, c_i, v)
                cell.border = thin_border
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.font = font_bold if c_i == 14 else font_data
                if c_i == 16:
                    cell.number_format = "0.0%"
                elif c_i == 17:
                    cell.number_format = "$#,##0.00"
                elif c_i == 18:
                    cell.number_format = "+$#,##0.00;-$#,##0.00;$0.00"
                elif c_i == 19:
                    cell.number_format = '+0.00"R";-0.00"R";0.00"R"'
                if c_i in (18, 19):
                    if m_pn > 0:
                        cell.fill = fill_win
                        cell.font = font_win
                    elif m_pn < 0:
                        cell.fill = fill_sl
                        cell.font = font_sl

    # Tabla Serie de Equity en K:L
    wd.merge_cells("K3:L3")
    wd.cell(3, 11, "SERIE DE EQUITY")
    for c_i in (11, 12):
        c = wd.cell(3, c_i)
        c.fill = fill_subhdr
        c.font = font_header
        c.alignment = Alignment(horizontal="center", vertical="center")
    for c_i, h_txt in [(11, "Trade"), (12, "Balance (USD)")]:
        c = wd.cell(4, c_i, h_txt)
        c.fill = fill_header
        c.font = font_header
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    c_t0 = wd.cell(5, 11, "Inicio")
    c_b0 = wd.cell(5, 12, round(CAPITAL_INICIAL, 2))
    for c in (c_t0, c_b0):
        c.border = thin_border
        c.font = font_data
        c.alignment = Alignment(horizontal="center", vertical="center")
    c_b0.number_format = "$#,##0.00"

    if n_ops > 0:
        for i_eq, (_, row) in enumerate(df.iterrows(), start=6):
            ct = wd.cell(i_eq, 11, str(row["ID_Trade"]))
            cb = wd.cell(i_eq, 12, round(float(row["Balance_USD"]), 2))
            for c in (ct, cb):
                c.border = thin_border
                c.font = font_data
                c.alignment = Alignment(horizontal="center", vertical="center")
            cb.number_format = "$#,##0.00"

    last_eq_row = 5 + n_ops
    if n_ops >= 1:
        chart_eq = LineChart()
        chart_eq.title = f"Curva de Equity Neta ({VERSION})"
        chart_eq.style = 10
        chart_eq.y_axis.title = "Balance (USD)"
        chart_eq.x_axis.title = "Operación"
        chart_eq.legend = None
        chart_eq.width = 18.5
        chart_eq.height = 8.2

        data_eq = Reference(wd, min_col=12, min_row=4, max_row=last_eq_row)
        cats_eq = Reference(wd, min_col=11, min_row=5, max_row=last_eq_row)
        chart_eq.add_data(data_eq, titles_from_data=True)
        chart_eq.set_categories(cats_eq)
        if chart_eq.series:
            s0 = chart_eq.series[0]
            s0.graphicalProperties.line.solidFill = "0284C7"
            s0.graphicalProperties.line.width = 26000
            s0.marker.symbol = "circle"
            s0.marker.size = 5
        wd.add_chart(chart_eq, "A20")

    chart_bar = BarChart()
    chart_bar.type = "col"
    chart_bar.title = "PnL Neto por Activo (USDT)"
    chart_bar.style = 10
    chart_bar.y_axis.title = "PnL Neto (USDT)"
    chart_bar.x_axis.title = "Par"
    chart_bar.legend = None
    chart_bar.width = 18.5
    chart_bar.height = 8.2

    data_bar = Reference(wd, min_col=8, min_row=4, max_row=12)
    cats_bar = Reference(wd, min_col=1, min_row=5, max_row=12)
    chart_bar.add_data(data_bar, titles_from_data=True)
    chart_bar.set_categories(cats_bar)
    if chart_bar.series:
        chart_bar.series[0].graphicalProperties.solidFill = "0F766E"
    wd.add_chart(chart_bar, "A37" if n_ops >= 1 else "A20")

    dash_widths = {
        "A": 13.0, "B": 8.0, "C": 10.0, "D": 10.0, "E": 12.0,
        "F": 13.0, "G": 13.0, "H": 13.0, "I": 11.0,
        "J": 3.0, "K": 11.0, "L": 15.0, "M": 3.0,
        "N": 11.0, "O": 8.0, "P": 11.0, "Q": 11.0, "R": 12.0, "S": 10.0,
    }
    for col_letter, width in dash_widths.items():
        wd.column_dimensions[col_letter].width = width

    wb.save(XLSX_FILE)


# ==============================================================================
# 7. TELEGRAM: ALERTAS FILTRADAS, PANEL 4H ESTRUCTURADO Y COMANDOS
# ==============================================================================
def _ticker_corto(symbol: str) -> str:
    return symbol.replace("USDT", "").replace("XAUT", "XAU")


def _fmt_tabla(symbol: str, val: float) -> str:
    if symbol in ("XRPUSDT", "ADAUSDT", "SUIUSDT"):
        return f"{val:.3f}"
    if val >= 1000:
        return f"{val:.0f}"
    if val >= 100:
        return f"{val:.1f}"
    return f"{val:.2f}"


def enviar_mensaje_telegram(texto: str, reply_markup: dict = None, parse_mode: str = "HTML") -> None:
    if not TELEGRAM_TOKEN or not TELEGRAM_CHAT_ID:
        print("[WARN] Credenciales Telegram no configuradas (OBSIDIAN_TELEGRAM_TOKEN / OBSIDIAN_CHAT_ID).")
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage"
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto,
        "disable_web_page_preview": True,
    }
    if parse_mode:
        payload["parse_mode"] = parse_mode
    if reply_markup:
        payload["reply_markup"] = json.dumps(reply_markup)
    try:
        resp = requests.post(url, json=payload, timeout=12)
        if resp.status_code != 200:
            print(f"[WARN] Telegram HTTP {resp.status_code}: {resp.text[:160]}")
    except requests.RequestException as exc:
        print(f"[WARN] Error enviando Telegram: {exc}")


def enviar_excel_telegram(caption: str) -> None:
    if not TELEGRAM_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(XLSX_FILE):
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendDocument"
    try:
        with open(XLSX_FILE, "rb") as doc:
            resp = requests.post(
                url,
                data={"chat_id": TELEGRAM_CHAT_ID, "caption": caption},
                files={"document": (XLSX_FILE, doc)},
                timeout=20,
            )
            if resp.status_code != 200:
                print(f"[WARN] Telegram Excel HTTP {resp.status_code}: {resp.text[:160]}")
    except requests.RequestException as exc:
        print(f"[WARN] Error enviando Excel a Telegram: {exc}")


def construir_teclado_panel(kill_switch_activo: bool) -> dict:
    ks_lbl = "🛑 Kill Switch: ACTIVO" if kill_switch_activo else "🛡️ Kill Switch: OK"
    return {
        "inline_keyboard": [
            [
                {"text": "📊 Estado Ahora", "callback_data": "estado_ahora"},
                {"text": "📥 Bitácora Excel", "callback_data": "bitacora_excel"},
            ],
            [
                {"text": "📅 Resumen Mes", "callback_data": "resumen_mes"},
                {"text": ks_lbl, "callback_data": "estado_ks"},
            ],
        ]
    }


def construir_mensaje_estado(
    df_final: pd.DataFrame,
    huds: dict,
    abiertos_validos: list,
    dd_actual_r: float,
    kill_switch_activo: bool,
    ahora: datetime = None,
) -> str:
    if ahora is None:
        ahora = datetime.now(TZ_UTC4)
    mes_actual = ahora.strftime("%Y-%m")
    balance = float(df_final["Balance_USD"].iloc[-1]) if not df_final.empty else CAPITAL_INICIAL

    if not df_final.empty:
        sub_mes = df_final[df_final["Mes"].astype(str) == mes_actual]
        ops_mes = len(sub_mes)
        pnl_mes = float(sub_mes["PnL_Neto"].sum())
    else:
        ops_mes = 0
        pnl_mes = 0.0

    ks_txt = "🛑 ACTIVO" if kill_switch_activo else f"🟢 OK ({dd_actual_r:.1f}/{MAX_DD_KILL_SWITCH_R:.0f}R)"
    estado_global = (
        "🛑 BLOQUEADO (Kill Switch)"
        if kill_switch_activo
        else (
            f"🔒 CUPO LLENO ({len(abiertos_validos)}/{MAX_POSICIONES_SIMULTANEAS})"
            if len(abiertos_validos) >= MAX_POSICIONES_SIMULTANEAS
            else "⏳ ESCANEANDO 4H"
        )
    )

    lineas = [
        f"⚡ <b>OBSIDIAN</b>  ·  {ahora.strftime('%d/%m %H:%M')} UTC-4",
        "━━━━━━━━━━━━━━━━━━",
        f"💰 Balance: <b>${balance:.2f}</b>  |  Mes: <b>{ops_mes} ops ({pnl_mes:+.2f}$)</b>",
        f"📌 Cupo: <b>{len(abiertos_validos)}/{MAX_POSICIONES_SIMULTANEAS}</b>  |  🛡️ KS: <b>{ks_txt}</b>",
        f"📡 Estado: <b>{estado_global}</b>",
    ]

    if abiertos_validos:
        lineas.append("━━━━━━━━━━━━━━━━━━")
        lineas.append("🔥 <b>POSICIONES ABIERTAS</b>")
        for op in abiertos_validos:
            sym = op["symbol"]
            ico = "🟢" if op["direccion"] == "LONG" else "🔴"
            sp = "+" if op["pnl_vivo"] >= 0 else ""
            lineas.append(
                f"{ico} <b>{_ticker_corto(sym)} {op['direccion']}</b> @ <code>{formatear_precio(sym, op['entrada'])}</code>\n"
                f"   PnL: <b>{sp}${op['pnl_vivo']:.2f} ({sp}{op['r_vivo']:.2f}R)</b>\n"
                f"   SL: <code>{formatear_precio(sym, op['sl_duro'])}</code> | Trail: <code>{formatear_precio(sym, op['trail'])}</code>"
            )

    lineas.append("━━━━━━━━━━━━━━━━━━")
    lineas.append("<b>VIGILANCIA 4H (L &gt; / S &lt;)</b>")

    tabla = ["PAR    PRECIO   L &gt;   /  S &lt;"]
    for sym in SYMBOLS:
        h = huds.get(sym, {})
        if not h:
            tabla.append(f"⚪{_ticker_corto(sym):<4} {'N/A':>7}   ---   /  ---")
            continue
        ico = "🟢" if h.get("sesgo") == "ALCISTA" else "🔴"
        p_txt = _fmt_tabla(sym, h.get("precio", 0.0))
        l_txt = _fmt_tabla(sym, h.get("don_hi_ent", 0.0))
        s_txt = _fmt_tabla(sym, h.get("don_lo_ent", 0.0))
        tabla.append(f"{ico}{_ticker_corto(sym):<4} {p_txt:>7} {l_txt:>6} / {s_txt:<6}")

    lineas.extend([f"<code>{fila}</code>" for fila in tabla])
    return "\n".join(lineas)


def construir_resumen_mensual_texto(df_final: pd.DataFrame) -> str:
    if df_final.empty:
        return f"📅 <b>{VERSION}</b>\nAún no hay operaciones cerradas en la bitácora."
    lineas = [f"📅 <b>{VERSION} · Resumen Mensual</b>", "━━━━━━━━━━━━━━━━━━"]
    tabla = ["MES     OPS  WR    NETO    R"]
    for mes_str in sorted(df_final["Mes"].astype(str).unique().tolist()):
        sub = df_final[df_final["Mes"].astype(str) == mes_str]
        n, _, _, wr, _, _, pn, er = _metricas_grupo(sub)
        tabla.append(f"{mes_str:<7} {n:>3} {wr*100:>3.0f}% {pn:>+7.2f} {er:>+5.2f}R")
    lineas.extend([f"<code>{fila}</code>" for fila in tabla])
    return "\n".join(lineas)


def procesar_comandos_telegram(
    estado: dict,
    df_final: pd.DataFrame,
    huds: dict,
    abiertos_validos: list,
    dd_actual_r: float,
) -> bool:
    if not TELEGRAM_TOKEN:
        return False
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/getUpdates"
    offset = int(estado.get("ultimo_update_id", 0)) + 1
    try:
        resp = requests.get(url, params={"offset": offset, "timeout": 3}, timeout=8)
        data = resp.json()
    except Exception:
        return False

    hubo_cambios = False
    for upd in data.get("result", []):
        upd_id = int(upd["update_id"])
        estado["ultimo_update_id"] = max(int(estado.get("ultimo_update_id", 0)), upd_id)
        hubo_cambios = True

        if "message" in upd and "text" in upd["message"]:
            txt = upd["message"]["text"].strip().lower()
            if txt in ("/bitacora", "/excel"):
                enviar_excel_telegram(f"📥 Bitácora Cuantitativa {VERSION} ({len(df_final)} ops)")
            elif txt in ("/estado", "/start"):
                msg = construir_mensaje_estado(
                    df_final, huds, abiertos_validos, dd_actual_r, bool(estado["kill_switch_activo"])
                )
                enviar_mensaje_telegram(msg, construir_teclado_panel(bool(estado["kill_switch_activo"])))
            elif txt == "/mes":
                enviar_mensaje_telegram(construir_resumen_mensual_texto(df_final))
            elif txt == "/reset_killswitch":
                estado["kill_switch_activo"] = False
                estado["kill_switch_motivo"] = ""
                enviar_mensaje_telegram(f"✅ <b>Kill Switch reiniciado</b> en {VERSION}. El escaneo se reanudará en el próximo ciclo.")

        elif "callback_query" in upd:
            cb = upd["callback_query"]
            cb_data = cb.get("data", "")
            cb_id = cb.get("id")
            try:
                requests.post(
                    f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/answerCallbackQuery",
                    json={"callback_query_id": cb_id},
                    timeout=5,
                )
            except Exception:
                pass

            if cb_data == "estado_ahora":
                msg = construir_mensaje_estado(
                    df_final, huds, abiertos_validos, dd_actual_r, bool(estado["kill_switch_activo"])
                )
                enviar_mensaje_telegram(msg, construir_teclado_panel(bool(estado["kill_switch_activo"])))
            elif cb_data == "bitacora_excel":
                enviar_excel_telegram(f"📥 Bitácora Cuantitativa {VERSION} ({len(df_final)} ops)")
            elif cb_data == "resumen_mes":
                enviar_mensaje_telegram(construir_resumen_mensual_texto(df_final))
            elif cb_data == "estado_ks":
                if estado["kill_switch_activo"]:
                    enviar_mensaje_telegram(
                        f"🛑 <b>Kill Switch ACTIVO</b>\nMotivo: {estado.get('kill_switch_motivo', 'Drawdown máximo')}\n"
                        f"Envía <code>/reset_killswitch</code> solo tras auditar tu bitácora."
                    )
                else:
                    enviar_mensaje_telegram(
                        f"🛡️ <b>Kill Switch en verde</b>\nDD actual: <b>{dd_actual_r:.2f}R</b> / Tope: <b>{MAX_DD_KILL_SWITCH_R:.0f}R</b>."
                    )

    return hubo_cambios


# ==============================================================================
# 8. ORQUESTADOR PRINCIPAL (EJECUCIÓN CADA 15 MIN EN GITHUB ACTIONS)
# ==============================================================================
def main() -> None:
    estado = cargar_estado()

    nuevos_cerrados = []
    ops_abiertas = []
    todos_eventos = []
    huds = {}
    pares_stale = []

    for sym in SYMBOLS:
        res = simular_activo(sym)
        nuevos_cerrados.extend(res["cerrados"])
        if res["en_op"] is not None:
            ops_abiertas.append(res["en_op"])
        todos_eventos.extend(res["eventos"])
        if res["hud"]:
            huds[sym] = res["hud"]
        if res.get("stale"):
            pares_stale.append(sym)
        time.sleep(0.15)

    # Monitoreo de salud del feed con debounce (2 ciclos consecutivos antes de alertar)
    if len(pares_stale) >= 4:
        estado["fallos_feed_consecutivos"] = int(estado.get("fallos_feed_consecutivos", 0)) + 1
        if estado["fallos_feed_consecutivos"] == 2:
            enviar_mensaje_telegram(
                f"⚠️ ALERTA FEED {VERSION}: {len(pares_stale)}/8 pares con velas 4H atrasadas o vacías "
                f"({', '.join(pares_stale)}). Revisar API Bitget."
            )
    else:
        estado["fallos_feed_consecutivos"] = 0

    now_ms = int(time.time() * 1000)
    ultimo_ts = int(float(estado.get("ultimo_ts_evento", TS_INICIO_OBSIDIAN_MS)))
    limite_retroactivo_ms = max(TS_INICIO_OBSIDIAN_MS, now_ms - VENTANA_CIERRE_VALIDO_MS)
    nuevos_cerrados = [
        t for t in nuevos_cerrados
        if int(float(t["TS_Salida_MS"])) >= limite_retroactivo_ms
    ]

    df_hist = cargar_csv_historico()
    ks_previo = bool(estado.get("kill_switch_activo", False))
    df_final, uids_validos, abiertos_validos, dd_actual_r, max_dd_usd = aplicar_filtros_cartera(
        df_hist, nuevos_cerrados, ops_abiertas, ks_previo
    )

    # Activación automática (latch) del Kill Switch si DD >= 18R
    if not ks_previo and dd_actual_r >= MAX_DD_KILL_SWITCH_R:
        estado["kill_switch_activo"] = True
        estado["kill_switch_motivo"] = f"Drawdown alcanzado: {dd_actual_r:.2f}R (tope {MAX_DD_KILL_SWITCH_R:.0f}R)"
        enviar_mensaje_telegram(
            f"🛑 KILL SWITCH DISPARADO EN {VERSION}\n"
            f"Motivo: {estado['kill_switch_motivo']}\n"
            f"Nuevas entradas bloqueadas hasta reseteo manual (/reset_killswitch)."
        )

    df_final.to_csv(CSV_FILE, index=False, encoding="utf-8")
    generar_excel_bitacora(df_final)

    # Alertas filtradas por uids_validos (24/7 en cada cierre de vela 4H)
    eventos_emitibles = sorted(
        [
            ev for ev in todos_eventos
            if int(ev["ts_evento"]) > ultimo_ts and str(ev["uid"]) in uids_validos
        ],
        key=lambda x: int(x["ts_evento"]),
    )

    max_ts_enviado = ultimo_ts
    for ev in eventos_emitibles:
        dt_ev = datetime.fromtimestamp(int(ev["ts_evento"]) / 1000.0, tz=TZ_UTC4)
        sym = ev["symbol"]
        if ev["tipo"] == "ENTRY":
            msg = (
                f"⚡ <b>OBSIDIAN · NUEVA ENTRADA (4H)</b>\n"
                f"━━━━━━━━━━━━━━━━━━\n"
                f"📌 Par: <b>{sym}.P</b>\n"
                f"📍 {ev['evento_txt']}\n"
                f"🎯 Entrada: <code>{formatear_precio(sym, ev['entrada'])}</code> | Riesgo: <b>${RIESGO_USD:.2f}</b>\n"
                f"🕒 {dt_ev.strftime('%d/%m/%Y · %H:%M')} UTC-4"
            )
        else:
            msg = (
                f"⚡ <b>OBSIDIAN · CIERRE DE OPERACIÓN (4H)</b>\n"
                f"━━━━━━━━━━━━━━━━━━\n"
                f"📌 Par: <b>{sym}.P</b>  ·  {ev['evento_txt']}\n"
                f"🎯 Ent: <code>{formatear_precio(sym, ev['entrada'])}</code> → Sal: <code>{formatear_precio(sym, ev['salida'])}</code>\n"
                f"💵 PnL Neto: <b>{ev['pnl_neto']:+.2f} USD ({ev['r_mult']:+.2f}R)</b> | Costo: <code>{ev['costo_r']:.3f}R</code>\n"
                f"⏱ Duración: {ev['dur_h']:.1f}h  ·  {dt_ev.strftime('%d/%m/%Y · %H:%M')} UTC-4"
            )
        enviar_mensaje_telegram(msg)
        max_ts_enviado = max(max_ts_enviado, int(ev["ts_evento"]))

    if max_ts_enviado > ultimo_ts:
        estado["ultimo_ts_evento"] = max_ts_enviado

    procesar_comandos_telegram(estado, df_final, huds, abiertos_validos, dd_actual_r)

    # Reporte de panel cada 4H en horario diurno (08, 12, 16, 20 UTC-4) + Excel diario a las 20:00 UTC-4
    ahora = datetime.now(TZ_UTC4)
    clave_hora = ahora.strftime("%Y-%m-%d_%H")
    clave_dia = ahora.strftime("%Y-%m-%d")

    if ahora.hour in HORAS_REPORTE_PANEL_UTC4 and ahora.minute < 20:
        if estado.get("ultima_hora_reporte") != clave_hora:
            msg_estado = construir_mensaje_estado(
                df_final, huds, abiertos_validos, dd_actual_r, bool(estado["kill_switch_activo"]), ahora=ahora
            )
            enviar_mensaje_telegram(msg_estado, construir_teclado_panel(bool(estado["kill_switch_activo"])))
            estado["ultima_hora_reporte"] = clave_hora

    if ahora.hour == HORA_CIERRE_DIARIO_UTC4 and ahora.minute < 20:
        if estado.get("ultimo_cierre_diario") != clave_dia:
            enviar_excel_telegram(f"📊 Resumen Diario ({ahora.strftime('%d/%m/%Y')}) · {VERSION}")
            estado["ultimo_cierre_diario"] = clave_dia

    guardar_estado(estado)
    print(
        f"[OK] {VERSION} ejecutado | Ops bitácora: {len(df_final)} | "
        f"Vivas: {len(abiertos_validos)}/{MAX_POSICIONES_SIMULTANEAS} | "
        f"DD: {dd_actual_r:.2f}R | Stale: {len(pares_stale)}"
    )


if __name__ == "__main__":
    main()