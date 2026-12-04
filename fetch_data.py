#!/usr/bin/env python3
"""Recolecta mercados en lote y escribe data.json (para GitHub Pages)."""
import csv, html as html_lib, io, json, os, time, datetime as dt
import logging
import re
import unicodedata
import zipfile
from urllib.parse import urljoin
try:
    import truststore
    truststore.inject_into_ssl()
except Exception:
    # Si el paquete no está disponible o no puede integrarse, requests conserva
    # su validación TLS normal; nunca se desactiva la verificación del certificado.
    pass
import pandas as pd, requests, yfinance as yf
logging.getLogger("yfinance").setLevel(logging.CRITICAL)

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, "data.json")
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"}
NOW = dt.datetime.now(dt.timezone.utc)

MERVAL = "YPFD PAMP GGAL BMA TGSU2 CEPU BBAR BYMA TXAR LOMA CRES EDN ALUA SUPV VALO TRAN ECOG TGNO4 METR".split()
ETFS = set("SPY QQQ IWM DIA EEM EWZ XLE XLF XLK XLV XLY XLP XLU XLI XLB ARKK GLD SLV IBIT ETHA EFA VEA VWO IVV VTI VOO "
           "TLT HYG LQD XOP XBI SMH SOXX IEMG FXI KWEB EWW EWJ EWY EWG EWH EWT URA GDX GDXJ USO UNG IYR VNQ OIH ITA ICLN "
           "SH SDS SQQQ TQQQ SOXL UVXY VXX BITO".split())
# país: (moneda, tipo de tasa)
LATAM = {
    "Argentina": ("ARS", "Sin tasa objetivo"), "Bolivia": ("BOB", "TRe · referencia, no TPM"), "Brasil": ("BRL", "Selic meta"),
    "Chile": ("CLP", "TPM"), "Colombia": ("COP", "Tasa de intervención"), "Costa Rica": ("CRC", "TPM"),
    "Ecuador": ("USD", "Dolarizado"), "El Salvador": ("USD", "Dolarizado"), "Guatemala": ("GTQ", "Tasa líder"),
    "Honduras": ("HNL", "Tasa de política"), "México": ("MXN", "Tasa objetivo"), "Panamá": ("USD", "Dolarizado"),
    "Paraguay": ("PYG", "Tasa de política"), "Perú": ("PEN", "Tasa de referencia"),
    "República Dominicana": ("DOP", "Tasa de política"), "Uruguay": ("UYU", "TPM"), "Venezuela": ("VES", "Tasa de referencia"),
}

EMBI_BCRD_URL = "https://cdn.bancentral.gov.do/documents/entorno-internacional/documents/Serie_Historica_Spread_del_EMBI.xlsx"
EMBI_MONITOR_URL = "https://ncachanosky.github.io/argentina-economic-monitor/data/country_risk.csv"
EMBI_CACHE = os.path.join(ROOT, "history", "embi_daily.json")
EMBI_NEWS_CACHE = os.path.join(ROOT, "history", "embi_news.json")
EMBI_COLUMN_ALIASES = {
    "Argentina": ("ARGENTINA",), "Bolivia": ("BOLIVIA",), "Brasil": ("BRASIL", "BRAZIL"),
    "Chile": ("CHILE",), "Colombia": ("COLOMBIA",), "Costa Rica": ("COSTA RICA", "COSTARICA"),
    "Ecuador": ("ECUADOR",), "El Salvador": ("EL SALVADOR", "ELSALVADOR"),
    "Guatemala": ("GUATEMALA",), "Honduras": ("HONDURAS",), "México": ("MEXICO",),
    "Panamá": ("PANAMA",), "Paraguay": ("PARAGUAY",), "Perú": ("PERU",),
    "República Dominicana": ("REPUBLICA DOMINICANA", "REP DOM", "REPDOM", "DOMINICAN REPUBLIC"),
    "Uruguay": ("URUGUAY",), "Venezuela": ("VENEZUELA",),
}


def log(*a): print(*a, flush=True)


def get(url, retries=4, **kw):
    for i in range(retries):
        try:
            r = requests.get(url, headers=UA, timeout=30, **kw)
            r.raise_for_status()
            return r
        except Exception as e:
            log(f"  retry {i+1}/{retries} {url[:70]}: {e}")
            time.sleep(2 ** i)
    raise RuntimeError(f"fallo: {url}")


def num(x):
    try:
        v = float(x)
        return None if v != v else round(v, 6)
    except (TypeError, ValueError):
        return None


def _embi_key(value):
    value = unicodedata.normalize("NFKD", str(value)).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^A-Z0-9]+", "", value.upper())


def _embi_date(value):
    if isinstance(value, (dt.datetime, dt.date, pd.Timestamp)):
        return pd.Timestamp(value).date()
    if isinstance(value, (int, float)) and 20000 <= value <= 80000:
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=float(value))).date()
    parsed = pd.to_datetime(value, dayfirst=True, errors="coerce")
    return None if pd.isna(parsed) else parsed.date()


def _embi_number(value):
    if isinstance(value, str):
        value = value.strip().replace(" ", "").replace("%", "")
        if "," in value and "." in value:
            value = value.replace(".", "").replace(",", ".") if value.rfind(",") > value.rfind(".") else value.replace(",", "")
        else:
            value = value.replace(",", ".")
    return num(value)


def parse_bcrd_embi(content):
    """Parsea el último EMBI y su historia diaria del XLSX oficial del BCRD."""
    sheets = pd.read_excel(io.BytesIO(content), sheet_name=None, header=None, engine="openpyxl")
    aliases = {_embi_key(a): country for country, names in EMBI_COLUMN_ALIASES.items() for a in names}
    history = {}
    for frame in sheets.values():
        if frame.empty:
            continue
        rows = frame.astype(object).where(pd.notna(frame), "").values.tolist()
        header = None
        for i in range(min(len(rows), 60)):
            # Algunas hojas dividen los nombres en celdas de cabecera contiguas.
            for depth in (1, 2, 3):
                combined = [" ".join(str(rows[k][j]).strip() for k in range(i, min(i + depth, len(rows)))
                                      if str(rows[k][j]).strip()) for j in range(frame.shape[1])]
                country_cols = {}
                date_col = None
                for col, label in enumerate(combined):
                    key = _embi_key(label)
                    alias = next((a for a in sorted(aliases, key=len, reverse=True)
                                  if key == a or key.endswith(a) or a in key), None)
                    if alias:
                        country_cols[col] = aliases[alias]
                    if date_col is None and ("FECHA" in key or "DATE" in key):
                        date_col = col
                if date_col is not None and len(country_cols) >= 2:
                    header = (min(i + depth, len(rows)), date_col, country_cols)
                    break
            if header:
                break
        if not header:
            continue
        start, date_col, country_cols = header
        for row in rows[start:]:
            if date_col >= len(row):
                continue
            day = _embi_date(row[date_col])
            if day is None:
                continue
            for col, country in country_cols.items():
                if col >= len(row):
                    continue
                value = _embi_number(row[col])
                if value is None:
                    continue
                # El XLSX BCRD expresa el spread en porcentaje; el dashboard lo muestra en pb.
                bps = value if abs(value) >= 1000 else value * 100
                history.setdefault(country, {})[day.isoformat()] = round(bps, 1)
    latest = {}
    cutoff = (NOW.date() - dt.timedelta(days=730)).isoformat()
    for country, daily in history.items():
        series = [[day, value] for day, value in sorted(daily.items()) if day >= cutoff]
        if series:
            latest[country] = {"bps": series[-1][1], "date": series[-1][0],
                               "source": "BCRD · EMBIG", "series": series}
    return latest


def parse_monitor_embi(content):
    """Fallback diario publicado por el Monitor; detecta países por encabezado."""
    frame = pd.read_csv(io.BytesIO(content))
    aliases = {_embi_key(a): country for country, names in EMBI_COLUMN_ALIASES.items() for a in names}
    date_col = next((c for c in frame.columns if "DATE" in _embi_key(c) or "FECHA" in _embi_key(c)), frame.columns[0])
    country_cols = {}
    for col in frame.columns:
        key = _embi_key(col)
        alias = next((a for a in sorted(aliases, key=len, reverse=True) if key == a or a in key), None)
        if alias:
            country_cols[col] = aliases[alias]
    history = {}
    for _, row in frame.iterrows():
        day = _embi_date(row.get(date_col))
        if day is None:
            continue
        for col, country in country_cols.items():
            value = _embi_number(row.get(col))
            if value is None:
                continue
            history.setdefault(country, {})[day.isoformat()] = round(value, 1)
    latest = {}
    cutoff = (NOW.date() - dt.timedelta(days=730)).isoformat()
    for country, daily in history.items():
        series = [[day, value] for day, value in sorted(daily.items()) if day >= cutoff]
        if series:
            latest[country] = {"bps": series[-1][1], "date": series[-1][0],
                               "source": "Monitor Economía Argentina · EMBIG/BCRD", "series": series}
    return latest


def daily_embi():
    """EMBI diario: BCRD para la región y ArgentinaDatos/Ámbito para Argentina."""
    cache = {}
    if os.path.exists(EMBI_CACHE):
        try:
            cache = json.load(open(EMBI_CACHE, encoding="utf-8"))
        except Exception:
            cache = {}
    if not isinstance(cache, dict):
        cache = {}
    data = cache.get("data", {})
    if not isinstance(data, dict):
        data = {}
    today = NOW.date().isoformat()
    if cache.get("bcrd_fetched_on") != today or not any(isinstance(v, dict) and v.get("series") for v in data.values()):
        try:
            fresh = parse_bcrd_embi(get(EMBI_BCRD_URL).content)
            if len(fresh) < 5:
                raise ValueError(f"solo se detectaron {len(fresh)} series en el XLSX; se reintentará")
            data.update(fresh)
            cache["bcrd_fetched_on"] = today
            log("  BCRD EMBI actualizado:", len(data), "países; último:", max(x["date"] for x in data.values()))
        except Exception as e:
            log("  BCRD EMBI no confirmado; se reintentará en la próxima ejecución:", e)
    if len(data) < 5 and cache.get("monitor_fetched_on") != today:
        try:
            fresh = parse_monitor_embi(get(EMBI_MONITOR_URL).content)
            if len(fresh) < 5:
                raise ValueError(f"solo se detectaron {len(fresh)} series en el CSV; se reintentará")
            data.update(fresh)
            cache["monitor_fetched_on"] = today
            log("  EMBI actualizado desde Monitor:", len(fresh), "países")
        except Exception as e:
            log("  Monitor EMBI no confirmado; se reintentará:", e)
    if cache.get("argentina_fetched_on") != today:
        try:
            ar = get("https://api.argentinadatos.com/v1/finanzas/indices/riesgo-pais/ultimo").json()
            if ar.get("fecha") and num(ar.get("valor")) is not None:
                previous = data.get("Argentina", {})
                daily = {str(p[0])[:10]: num(p[1]) for p in (previous.get("series", []) if isinstance(previous, dict) else [])
                         if isinstance(p, (list, tuple)) and len(p) >= 2 and num(p[1]) is not None}
                daily[str(ar["fecha"])[:10]] = round(num(ar["valor"]), 1)
                cutoff = (NOW.date() - dt.timedelta(days=730)).isoformat()
                series = [[day, value] for day, value in sorted(daily.items()) if day >= cutoff]
                data["Argentina"] = {"bps": round(num(ar["valor"])), "date": str(ar["fecha"])[:10],
                                     "source": "ArgentinaDatos · Ámbito", "series": series}
                cache["argentina_fetched_on"] = today
        except Exception as e:
            log("  Argentina EMBI; se conserva valor previo:", e)
        os.makedirs(os.path.dirname(EMBI_CACHE), exist_ok=True)
    os.makedirs(os.path.dirname(EMBI_CACHE), exist_ok=True)
    json.dump({**cache, "data": data}, open(EMBI_CACHE, "w", encoding="utf-8"), ensure_ascii=False)
    return data


def daily_embi_news():
    """Noticias financieras recientes por país; son contexto, no una causa probada del EMBI."""
    cache = {}
    if os.path.exists(EMBI_NEWS_CACHE):
        try:
            cache = json.load(open(EMBI_NEWS_CACHE, encoding="utf-8"))
        except Exception:
            cache = {}
    if not isinstance(cache, dict):
        cache = {}
    today = NOW.date().isoformat()
    articles = cache.get("data", {}) if isinstance(cache, dict) else {}
    if not isinstance(articles, dict):
        articles = {}
    if cache.get("fetched_on") != today:
        terms = ' (debt OR bonds OR sovereign OR "credit rating" OR inflation OR currency OR fiscal OR deuda OR bonos OR "riesgo país" OR inflación OR finanzas)'
        names = {
            "Brasil": '("Brazil" OR "Brasil")', "México": '("Mexico" OR "México")',
            "Panamá": '("Panama" OR "Panamá")', "Perú": '("Peru" OR "Perú")',
            "República Dominicana": '("Dominican Republic" OR "República Dominicana")',
            "Costa Rica": '"Costa Rica"', "El Salvador": '"El Salvador"',
        }
        updated = dict(articles)
        countries = list(LATAM)
        for index, country in enumerate(countries):
            query = names.get(country, f'"{country}"') + terms
            try:
                response = requests.get("https://api.gdeltproject.org/api/v2/doc/doc", headers=UA,
                                        params={"query": query, "mode": "ArtList", "format": "json",
                                                "timespan": "24h", "maxrecords": 5, "sort": "DateDesc"},
                                        timeout=15)
                response.raise_for_status()
                payload = response.json()
                candidates = payload.get("articles", []) if isinstance(payload, dict) else []
                article = next((a for a in candidates if a.get("title") and a.get("url")), None)
                if article:
                    updated[country] = {"title": re.sub(r"\s+", " ", str(article["title"])).strip(),
                                        "url": article["url"], "source": article.get("domain") or "GDELT",
                                        "date": article.get("seendate"), "provider": "GDELT"}
                else:
                    updated[country] = None
            except Exception as e:
                log("EMBI news", country, e)
                updated.setdefault(country, None)
            if index < len(countries) - 1:
                time.sleep(5.1)  # respeta el intervalo recomendado por la API pública
        articles = updated
        os.makedirs(os.path.dirname(EMBI_NEWS_CACHE), exist_ok=True)
        json.dump({"fetched_on": today, "data": articles},
                  open(EMBI_NEWS_CACHE, "w", encoding="utf-8"), ensure_ascii=False)
    return articles


# ---------- Yahoo Finance en lotes (delay ~15 min; cierre fuera de horario) ----------
def yf_batch(symbols, size=80, period="1mo", _retry=False):
    out = {}
    for i in range(0, len(symbols), size):
        chunk = symbols[i:i + size]
        df = None
        for k in range(3):
            try:
                df = yf.download(" ".join(chunk), period=period, interval="1d", group_by="ticker",
                                 progress=False, threads=False, auto_adjust=False)
                break
            except Exception as e:
                log("  yf retry", k, e); time.sleep(3 * (k + 1))
        if df is None or df.empty:
            continue
        for s in chunk:
            try:
                d = (df[s] if isinstance(df.columns, pd.MultiIndex) else df).dropna(subset=["Close"])
                if d.empty:
                    continue
                l, p = d.iloc[-1], (d.iloc[-2] if len(d) > 1 else None)
                last, prev = num(l["Close"]), num(p["Close"]) if p is not None else None
                out[s] = dict(o=num(l["Open"]), l=last, h=num(l["High"]), lw=num(l["Low"]), v=num(l["Volume"]),
                              c=round((last / prev - 1) * 100, 3) if last and prev else None,
                              date=str(d.index[-1].date()),
                              series=[[str(ix.date()), num(v)] for ix, v in d["Close"].items()])
            except Exception as e:
                log("  skip", s, e)
        time.sleep(1.5)  # evita rate-limit
    miss = [x for x in symbols if x not in out]
    if miss and not _retry:  # reintenta una vez los que fallaron
        time.sleep(3)
        out.update(yf_batch(miss, size=size, period=period, _retry=True))
    return out


# ---------- BYMA ----------
def byma_cedears():
    """Padrón + cotizaciones de CEDEARs desde BYMA Data (público, delay ~20 min)."""
    url = "https://open.bymadata.com.ar/vanoms-be-core/rest/api/bymadata/free/cedears"
    body = {"excludeZeroPxAndQty": True, "T2": True, "T1": False, "T0": False, "Content-Type": "application/json"}
    for i in range(4):
        try:
            r = requests.post(url, json=body, headers={**UA, "Content-Type": "application/json"}, timeout=40, verify=False)
            r.raise_for_status()
            j = r.json()
            data = _byma_records(j)
            if data:
                log("  byma campos:", list(data[0].keys())[:30])
                break
        except Exception as e:
            log("  byma retry", i, e); time.sleep(2 ** i)
    else:
        raise RuntimeError("BYMA sin datos")

    def pick(d, *keys):
        for k in keys:
            value = _ci_get(d, k)
            if value not in (None, ""):
                if isinstance(value, dict):
                    value = value.get("value") or value.get("amount")
                return num(value)
        return None

    ratios = {}
    p = os.path.join(ROOT, "config", "cedears_ratios.csv")  # opcional: symbol,ratio
    if os.path.exists(p):
        ratios = {r["symbol"]: r["ratio"] for r in csv.DictReader(open(p, encoding="utf-8"))}
    rows = []
    for d in data:
        if not isinstance(d, dict):
            continue
        s = _ci_get(d, "symbol", "ticker", "instrument")
        if isinstance(s, dict):
            s = s.get("symbol") or s.get("ticker")
        s = str(s).strip().upper() if s else ""
        ccy = _ci_get(d, "denominationCcy", "currency", "currencyCode", "settlementCurrency")
        if not s or (ccy and str(ccy).upper() not in ("ARS", "PESOS", "ARG")):
            continue
        last = pick(d, "trade", "last", "lastPrice", "price", "closingPrice", "settlementPrice")
        prev = pick(d, "previousClosingPrice", "previous_closing", "previousSettlementPrice")
        chg = pick(d, "priceVariation", "variation", "imbalance")
        if chg is None and last and prev:
            chg = round((last / prev - 1) * 100, 3)
        rows.append(dict(t=s, n=_ci_get(d, "denominacion", "name", "description") or s, o=pick(d, "openingPrice", "opening_price"), l=last, c=chg,
                         h=pick(d, "tradingHighPrice", "high", "highPrice"), lw=pick(d, "tradingLowPrice", "low", "lowPrice"),
                         v=pick(d, "volumeNominal", "tradedVolume", "volume"), type="ETF" if s in ETFS else "Acción",
                         ratio=ratios.get(s)))
    syms = {r["t"] for r in rows}  # descarta variantes (AAPLC, AAPLD...) si existe el símbolo base
    rows = [r for r in rows if not (len(r["t"]) > 3 and r["t"][-1] in "BCD" and r["t"][:-1] in syms)]
    caps = market_caps([r["t"] for r in rows if r["type"] != "ETF"])
    for r in rows:  # sector/industria del subyacente + capitalización (para el mapa)
        r["s"], r["i"] = ("ETFs", "") if r["type"] == "ETF" else US_INFO.get(r["t"], ("Otros (fuera de S&P/Nasdaq)", ""))
        r["cap"] = caps.get(r["t"])
    return rows


def merval():
    q = yf_batch([f"{s}.BA" for s in MERVAL])
    return [dict(t=s, n=s, **{k: q[f"{s}.BA"][k] for k in ("o", "l", "c", "h", "lw", "v")}) for s in MERVAL if f"{s}.BA" in q]


# ---------- SPY / QQQ ----------
US_INFO = {}  # ticker -> (sector, industria); lo reutilizan los CEDEARs


def _ci_get(obj, *names):
    """Case-insensitive field lookup for inconsistent upstream JSON keys."""
    if not isinstance(obj, dict):
        return None
    fields = {str(k).lower().replace("_", ""): v for k, v in obj.items()}
    for name in names:
        value = fields.get(name.lower().replace("_", ""))
        if value is not None:
            return value
    return None


def _byma_records(payload):
    """Unwrap BYMA's list/dict envelopes, including nested list responses."""
    if isinstance(payload, list):
        records = []
        for item in payload:
            if isinstance(item, (list, dict)):
                records.extend(_byma_records(item))
        return records
    if isinstance(payload, dict):
        if _ci_get(payload, "symbol", "ticker"):
            return [payload]
        for key in ("data", "result", "results", "items", "content", "records"):
            nested = _ci_get(payload, key)
            if isinstance(nested, (list, dict)):
                records = _byma_records(nested)
                if records:
                    return records
    return []


def market_caps(tickers, budget_s=240, workers=4):
    """Capitalización por ticker (yfinance fast_info). Cache de 14 días en history/marketcap.json."""
    from concurrent.futures import ThreadPoolExecutor
    p = os.path.join(ROOT, "history", "marketcap.json")
    cache = json.load(open(p)) if os.path.exists(p) else {}
    now = time.time()
    todo = [t for t in dict.fromkeys(tickers) if t not in cache or not isinstance(cache[t], dict)
            or now - cache[t].get("ts", 0) > 14 * 86400]
    t0 = time.time()

    def one(t):
        if time.time() - t0 > budget_s:  # lo que falte se completa en la próxima corrida
            return t, "skip"
        for _ in range(2):
            try:
                return t, num(yf.Ticker(t.replace(".", "-")).fast_info["marketCap"])
            except Exception:
                time.sleep(1)
        return t, None

    with ThreadPoolExecutor(workers) as ex:
        for t, v in ex.map(one, todo):
            if v != "skip":
                cache[t] = {"cap": v, "ts": now}
    os.makedirs(os.path.dirname(p), exist_ok=True)
    json.dump(cache, open(p, "w"))
    return {t: cache.get(t, {}).get("cap") for t in tickers}


ICB2GICS = {"Technology": "Information Technology", "Telecommunications": "Communication Services",
            "Basic Materials": "Materials"}  # Wikipedia usa ICB para el Nasdaq-100 y GICS para el S&P 500


def wiki_table(url, minrows):
    """Busca la tabla de componentes: columna ticker/symbol + empresa/security, con suficientes filas."""
    seen = []
    html = get(url).text
    try:
        tables = pd.read_html(io.StringIO(html), flavor="lxml")
    except (ImportError, ValueError):
        tables = pd.read_html(io.StringIO(html))
    for df in tables:
        cols = []
        for col in df.columns:
            if isinstance(col, tuple):
                parts = [str(x).strip() for x in col if str(x).strip() and not str(x).startswith("Unnamed")]
                cols.append(" ".join(parts))
            else:
                cols.append(str(col).strip())
        df.columns = cols
        keyed = {re.sub(r"[^a-z0-9]+", "", c.lower()): c for c in df.columns}
        t = next((c for k, c in keyed.items() if k.startswith(("ticker", "symbol"))), None)
        n = next((c for k, c in keyed.items() if k.startswith(("company", "security", "name"))), None)
        if len(df) > 50:
            seen.append((list(df.columns)[:6], len(df)))
        usable = df[df[t].notna()] if t else df.iloc[0:0]
        if t and n and len(usable) >= minrows:
            sc = next((c for k, c in keyed.items() if k in ("gicssector", "icbindustry", "sector", "industry")), None)
            ic = next((c for k, c in keyed.items() if k in ("gicssubindustry", "icbsubsector", "subindustry", "subsector")), None)
            result = {}
            for _, r in usable.iterrows():
                ticker = str(r[t]).replace(".", "-").strip()
                if not ticker or ticker.lower() == "nan":
                    continue
                name = str(r[n]).strip() if pd.notna(r[n]) else ticker
                sector = str(r[sc]).strip() if sc and pd.notna(r[sc]) else "Otros"
                industry = str(r[ic]).strip() if ic and pd.notna(r[ic]) else ""
                result[ticker] = (name, ICB2GICS.get(sector, sector), industry)
            if len(result) >= minrows:
                return result
    raise ValueError(f"no se encontró la tabla en {url}; tablas grandes vistas: {seen}")


def us_components():
    # QQQ constituent page is intermittently unavailable; keep the SPY component set.
    spy = wiki_table("https://en.wikipedia.org/wiki/List_of_S%26P_500_companies", 400)
    info = spy
    idx = {t: "SPY" for t in info}
    US_INFO.update({t: (v[1], v[2]) for t, v in info.items()})
    q = yf_batch(sorted(info), size=100, period="5d")
    caps = market_caps(sorted(q))
    return [dict(t=t, n=info[t][0], idx=idx[t], s=info[t][1], i=info[t][2], cap=caps.get(t),
                 **{k: q[t][k] for k in ("o", "l", "c", "h", "lw")}) for t in sorted(q)]

# ---------- FX ----------
def fx_eur():
    s = (NOW - dt.timedelta(days=730)).date()
    j = get(f"https://api.frankfurter.dev/v1/{s}..?base=USD&symbols=EUR").json()["rates"]
    ds = sorted(j)
    last, prev, d = j[ds[-1]]["EUR"], j[ds[-2]]["EUR"], ds[-1]
    usdeur = [[day, round(j[day]["EUR"], 7)] for day in ds]
    eurusd = [[day, round(1 / j[day]["EUR"], 7)] for day in ds]
    mk = lambda series, a, b: dict(last=round(a, 5), chg=round((a / b - 1) * 100, 3),
                                   date=d, series=series, source="Frankfurter · cotizaciones de referencia")
    return {"USDEUR": mk(usdeur, last, prev), "EURUSD": mk(eurusd, 1 / last, 1 / prev)}


def fx_pairs(eur_data):
    """Empareja cierres diarios USD/EUR y USD/ARS con sus inversos."""
    q = yf_batch(["ARS=X"], period="2y")
    ars = q.get("ARS=X", {}).get("series", [])

    def inverse(series):
        return [[day, round(1 / float(value), 10)] for day, value in series if num(value) and float(value) != 0]

    def pack(series, source):
        series = [[str(day)[:10], num(value)] for day, value in series if num(value) is not None and num(value) > 0]
        series.sort(key=lambda p: p[0])
        if not series:
            return {"last": None, "chg": None, "date": None, "series": [], "source": source}
        previous = series[-2][1] if len(series) > 1 else None
        last = series[-1][1]
        return {"last": last, "chg": round((last / previous - 1) * 100, 3) if previous else None,
                "date": series[-1][0], "series": series, "source": source}

    result = {}
    eur_source = (eur_data or {}).get("USDEUR", {})
    eur_series = eur_source.get("series", []) if isinstance(eur_source, dict) else []
    result["USDEUR"] = pack(eur_series, "Frankfurter · tipo de referencia")
    result["EURUSD"] = pack(inverse(eur_series), "Frankfurter · inverso de USD/EUR")
    result["USDARS"] = pack(ars, "Yahoo Finance · ARS=X · cierre diario")
    result["ARSUSD"] = pack(inverse(ars), "Yahoo Finance · inverso de ARS=X · cierre diario")
    return result


def latam_fx():
    ccys = sorted({c for c, _ in LATAM.values() if c not in ("USD", "VES")})
    q = yf_batch([f"{c}=X" for c in ccys], period="2y")
    return {c: q[f"{c}=X"] for c in ccys if f"{c}=X" in q}


RATE_SOURCE_URLS = {
    "Argentina": "https://www.bcra.gob.ar/archivos/Pdfs/PublicacionesEstadisticas/informes/informe-politica-monetaria-2026-T1.pdf",
    "Bolivia": "https://www.bcb.gob.bo/?q=otras-tablas-de-tasas",
    "Brasil": "https://api.bcb.gov.br/dados/serie/bcdata.sgs.432/dados/ultimos/2?formato=json",
    "Chile": "https://si3.bcentral.cl/estadisticas/Principal1/Web_Services/documentacion.html",
    "Colombia": "https://www.banrep.gov.co/es/glosario/tasa-interes-politica-monetaria",
    "Costa Rica": "https://www.bccr.fi.cr/",
    "Ecuador": "https://www.bce.fin.ec/",
    "El Salvador": "https://www.bcr.gob.sv/",
    "Guatemala": f"https://banguat.gob.gt/page/comunicados-de-prensa-{NOW.year}",
    "Honduras": "https://www.bch.hn/estadisticas-y-publicaciones-economicas/reportes-dinamicos/sector-monetario/tasa-de-polItica-monetaria",
    "México": "https://www.banxico.org.mx/tipcamb/llenarTasasInteresAction.do",
    "Panamá": "https://www.superbancos.gob.pa/",
    "Paraguay": "https://www.bcp.gov.py/",
    "Perú": "https://estadisticas.bcrp.gob.pe/estadisticas/series/api/PD12301MD/json",
    "República Dominicana": "https://www.bancentral.gov.do/Home/PressRoom",
    "Uruguay": "https://www.bcu.gub.uy/Politica-Economica-y-Mercados/Paginas/Tasa-1-Dia.aspx",
    "Venezuela": "https://www.bcv.org.ve/",
}
HONDURAS_XLSX_URL = "https://www.bch.hn/estadisticos/AM/Series%20Pblicas/Tasa%20de%20Pol%C3%ADtica%20Monetaria.xlsx?d=w7c147e05e17d409caee54245ffbc223b"
HONDURAS_XLSX_FALLBACKS = [
    HONDURAS_XLSX_URL + "&download=1",
    "https://www.bch.hn/estadisticos/AM/_api/web/GetFileByServerRelativeUrl('/estadisticos/AM/Series%20Pblicas/Tasa%20de%20Pol%C3%ADtica%20Monetaria.xlsx')/$value",
    "https://www.bch.hn/estadisticos/AM/_layouts/15/download.aspx?SourceUrl=%2Festadisticos%2FAM%2FSeries%20Pblicas%2FTasa%20de%20Pol%C3%ADtica%20Monetaria.xlsx",
    "https://www.bch.hn/estadisticos/AM/_layouts/15/WopiFrame.aspx?sourcedoc=%7B7C147E05-E17D-409C-AEE5-4245FFBC223B%7D&file=Tasa%20de%20Pol%C3%ADtica%20Monetaria.xlsx&action=download",
]
URUGUAY_COPOM_URL = "https://www.bcu.gub.uy/Politica-Economica-y-Mercados/Paginas/Comite-de-Politica-Monetaria.aspx"


def official_policy_rates():
    """Obtiene tasas desde bancos centrales; nunca rellena con una fuente de mercado."""
    rates = {}

    def save(country, value, date, source, url):
        value = num(value)
        if value is not None and date:
            rates[country] = {"value": value, "date": str(date)[:10], "source": source, "url": url}

    def latest_rate_workbook(url, terms, fallbacks=(), referer=None):
        """Lee XLSX oficiales y descarta páginas HTML o descargas incompletas."""
        session = requests.Session()
        session.headers.update(UA)
        if referer:
            try:
                session.get(referer, timeout=30)
            except Exception:
                pass
        candidates = list(dict.fromkeys((url, *fallbacks)))
        for candidate in candidates:
            try:
                headers = {"Referer": referer} if referer else {}
                response = session.get(candidate, headers=headers, timeout=30)
                response.raise_for_status()
                content = io.BytesIO(response.content)
                if not zipfile.is_zipfile(content):
                    log("  BCH devolvió una página o un archivo incompleto, no un XLSX; pruebo otra descarga")
                    continue
                content.seek(0)
                try:
                    frames = pd.read_excel(content, sheet_name=None, header=None, engine="openpyxl")
                except Exception as e:
                    log("  XLSX del BCH inválido; pruebo otra descarga:", e)
                    continue

                found = None
                for frame in frames.values():
                    if frame.empty:
                        continue
                    date_col = value_col = header_row = None
                    for row_i in range(min(40, len(frame))):
                        labels = [_embi_key(v) if pd.notna(v) else "" for v in frame.iloc[row_i].tolist()]
                        candidate_date = next((i for i, k in enumerate(labels) if any(t in k for t in ("FECHA", "DATE", "VIGENCIA", "PERIODO"))), None)
                        candidate_rate = next((i for i, k in enumerate(labels) if any(t in k for t in terms)), None)
                        if candidate_date is not None and candidate_rate is not None:
                            date_col, value_col, header_row = candidate_date, candidate_rate, row_i
                            break
                    if date_col is None and frame.shape[1] >= 2:
                        for row_i in range(min(40, len(frame))):
                            labels = [_embi_key(v) if pd.notna(v) else "" for v in frame.iloc[row_i].tolist()]
                            candidate_date = next((i for i, k in enumerate(labels) if any(t in k for t in ("FECHA", "DATE", "VIGENCIA", "PERIODO"))), None)
                            if candidate_date is not None:
                                date_col, value_col, header_row = candidate_date, frame.shape[1] - 1, row_i
                                break
                    if date_col is None or value_col is None:
                        continue
                    for _, row in frame.iloc[header_row + 1:].iterrows():
                        day = _embi_date(row.iloc[date_col]) if date_col < len(row) else None
                        value = _embi_number(row.iloc[value_col]) if value_col < len(row) else None
                        if day and value is not None and (found is None or day > found[0]):
                            found = (day, value)
                if found:
                    return found
                log("  XLSX del BCH válido pero sin filas reconocibles; pruebo otra descarga")
            except Exception as e:
                log("  descarga XLSX alternativa no disponible:", e)
        raise ValueError("el BCH no entregó un XLSX oficial íntegro; se conserva la tasa vacía")

    # Bolivia: la página oficial publica TRe MN y su período de vigencia.
    # La TRe es una referencia bancaria, no una TPM comparable con las metas de otros bancos centrales.
    try:
        url = "https://www.bcb.gob.bo/"
        plain = re.sub(r"<[^>]+>", " ", get(url).text)
        plain = re.sub(r"\s+", " ", plain)
        m = re.search(r"Tasa de referencia\s*\(TRe\).*?Del\s+(\d{1,2})/(\d{1,2})/(\d{4})\s+al\s+\d{1,2}/\d{1,2}/\d{4}\s+MN\s+([\d.,]+)", plain, re.I)
        if m:
            date = dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            save("Bolivia", _embi_number(m.group(4)), date, "BCB · TRe moneda nacional (referencia)", RATE_SOURCE_URLS["Bolivia"])
    except Exception as e:
        log("rate BO", e)

    # Brasil: serie oficial Selic meta del BCB.
    try:
        url = RATE_SOURCE_URLS["Brasil"]
        j = get(url).json()
        if j:
            save("Brasil", j[-1]["valor"], dt.datetime.strptime(j[-1]["data"], "%d/%m/%Y").date(), "BCB · SGS 432", url)
    except Exception as e:
        log("rate BR", e)

    # México: el sitio oficial de Banxico publica la tasa objetivo y su fecha más reciente.
    try:
        url = RATE_SOURCE_URLS["México"]
        page = get(url).text
        plain = re.sub(r"<[^>]+>", " ", page)
        plain = re.sub(r"\s+", " ", plain)
        m = re.search(r"Tasa objetivo\s+(\d{2}/\d{2}/\d{4})\s+([\d.,]+)", plain, re.I)
        if m:
            save("México", _embi_number(m.group(2)), dt.datetime.strptime(m.group(1), "%d/%m/%Y").date(), "Banco de México · tasa objetivo", url)
    except Exception as e:
        log("rate MX", e)

    # Colombia: tasa vigente y fecha de entrada en vigor en la página del BanRep.
    try:
        url = RATE_SOURCE_URLS["Colombia"]
        plain = re.sub(r"<[^>]+>", " ", get(url).text)
        plain = re.sub(r"\s+", " ", plain)
        m = re.search(r"Tasa actual\s*:\s*([\d.,]+)\s*%.*?Aplica desde el\s+(\d{1,2})\s+de\s+(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre)\s+de\s+(\d{4})", plain, re.I)
        if m:
            months = {"enero":1,"febrero":2,"marzo":3,"abril":4,"mayo":5,"junio":6,"julio":7,"agosto":8,"septiembre":9,"octubre":10,"noviembre":11,"diciembre":12}
            date = dt.date(int(m.group(4)), months[m.group(3).lower()], int(m.group(2)))
            save("Colombia", _embi_number(m.group(1)), date, "Banco de la República · tasa de política", url)
    except Exception as e:
        log("rate CO", e)

    # Guatemala: comunicados oficiales enumeran decisión, valor y fecha de vigencia.
    try:
        url = RATE_SOURCE_URLS["Guatemala"]
        plain = re.sub(r"<[^>]+>", " ", get(url).text)
        plain = re.sub(r"\s+", " ", plain)
        m = re.search(r"tasa de interés líder de política monetaria.*?en\s+([\d.,]+)\s*%\s+al\s+miércoles\s+(\d{1,2})\s+de\s+(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre)\s+de\s+(\d{4})", plain, re.I)
        if m:
            months = {"enero":1,"febrero":2,"marzo":3,"abril":4,"mayo":5,"junio":6,"julio":7,"agosto":8,"septiembre":9,"octubre":10,"noviembre":11,"diciembre":12}
            date = dt.date(int(m.group(4)), months[m.group(3).lower()], int(m.group(2)))
            save("Guatemala", _embi_number(m.group(1)), date, "Banco de Guatemala · tasa líder", url)
    except Exception as e:
        log("rate GT", e)

    # Honduras: serie TPM descargable en Excel desde el portal estadístico oficial del BCH.
    try:
        source_url = RATE_SOURCE_URLS["Honduras"]
        latest = latest_rate_workbook(HONDURAS_XLSX_URL,
                                      ("TPM", "TASAPOLITICAMONETARIA", "POLITICAMONETARIA"),
                                      HONDURAS_XLSX_FALLBACKS, referer=source_url)
        if latest:
            save("Honduras", latest[1], latest[0], "BCH · serie oficial TPM", source_url)
    except Exception as e:
        log("rate HN", e)

    # República Dominicana: el portal oficial publica la TPM vigente por mes.
    try:
        url = RATE_SOURCE_URLS["República Dominicana"]
        plain = re.sub(r"<[^>]+>", " ", get(url).text)
        plain = re.sub(r"\s+", " ", plain)
        m = re.search(r"Tasa de política monetaria\s+(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre)\s+(\d{4})\s+([\d.,]+)\s*%", plain, re.I)
        if m:
            months = {"enero":"01","febrero":"02","marzo":"03","abril":"04","mayo":"05","junio":"06","julio":"07","agosto":"08","septiembre":"09","octubre":"10","noviembre":"11","diciembre":"12"}
            date = f"{m.group(2)}-{months[m.group(1).lower()]}"
            save("República Dominicana", _embi_number(m.group(3)), date, "BCRD · tasa de política (dato mensual)", url)
    except Exception as e:
        log("rate DO", e)

    # Costa Rica: localizar el comunicado más reciente del BCCR y leer TPM + vigencia.
    try:
        home_url = RATE_SOURCE_URLS["Costa Rica"]
        home = get(home_url).text
        links = re.findall(r'href=["\']([^"\']+)["\'][^>]*>(.*?)</a>', home, re.I | re.S)
        candidates = [urljoin(home_url, href) for href, label in links
                      if "tasa-de-politica-monetaria" in _embi_key(href + " " + re.sub(r"<[^>]+>", " ", label))]
        for url in candidates[:5]:
            plain = re.sub(r"<[^>]+>", " ", get(url).text)
            plain = re.sub(r"\s+", " ", plain)
            m = re.search(r"(?:ubicarla|situarla|mantenerla).*?([\d.,]+)\s*%.*?a partir del\s+(\d{1,2})\s+de\s+(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre)", plain, re.I)
            if m:
                months = {"enero":1,"febrero":2,"marzo":3,"abril":4,"mayo":5,"junio":6,"julio":7,"agosto":8,"septiembre":9,"octubre":10,"noviembre":11,"diciembre":12}
                year_match = re.search(r"a partir del\s+\d{1,2}\s+de\s+\w+\s+de\s+(\d{4})", plain, re.I)
                year = int(year_match.group(1)) if year_match else NOW.year
                date = dt.date(year, months[m.group(3).lower()], int(m.group(2)))
                save("Costa Rica", _embi_number(m.group(1)), date, "BCCR · TPM", url)
                break
    except Exception as e:
        log("rate CR", e)

    # Paraguay: la portada oficial publica la TPM vigente; evita el Excel que devuelve 403.
    try:
        url = RATE_SOURCE_URLS["Paraguay"]
        plain = html_lib.unescape(re.sub(r"<[^>]+>", " ", get(url).text))
        plain = re.sub(r"\s+", " ", plain)
        m = re.search(r"Tasa de Pol[ií]tica Monetaria\s*\(TPM\)\s*([\d.,]+)\s*%", plain, re.I)
        if m:
            save("Paraguay", _embi_number(m.group(1)), NOW.date(), "BCP · TPM vigente (consulta al portal oficial)", url)
        else:
            raise ValueError("el portal oficial no mostró la tarjeta de TPM")
    except Exception as e:
        log("rate PY", e)

    # Perú: serie diaria oficial del BCRP, sin token.
    try:
        url = f"{RATE_SOURCE_URLS['Perú']}/{NOW.year}-1/{NOW.year}-12"
        payload = get(url).json()
        periods = payload.get("periods", [])
        for item in reversed(periods):
            values = item.get("values", [])
            value = num(values[0]) if values else None
            if value is not None:
                save("Perú", value, item.get("name"), "BCRP · serie PD12301MD", url)
                break
    except Exception as e:
        log("rate PE", e)

    # Chile: API oficial con token personal opcional (BCCH_TOKEN en entorno o GitHub Secrets).
    token = os.environ.get("BCCH_TOKEN")
    if token:
        try:
            start = (NOW.date() - dt.timedelta(days=15)).isoformat()
            end = NOW.date().isoformat()
            endpoint = "https://si3.bcentral.cl/SieteRestWS/SieteRestWS.ashx"
            params = {"token": token, "function": "GetSeries", "timeseries": "F022.TPM.TIN.D001.NO.Z.D",
                      "firstdate": start, "lastdate": end}
            observations = get(endpoint, params=params).json().get("Series", {}).get("Obs", [])
            if observations:
                last = observations[-1]
                date = dt.datetime.strptime(last["indexDateString"], "%d-%m-%Y").date()
                save("Chile", last["value"], date, "Banco Central de Chile · TPM", "https://si3.bcentral.cl/estadisticas/Principal1/Web_Services/documentacion.html")
        except Exception as e:
            log("rate CL", e)

    # Uruguay: el índice oficial del COPOM da decisión/fecha; la tabla diaria queda como respaldo.
    try:
        url = URUGUAY_COPOM_URL
        plain = html_lib.unescape(re.sub(r"<[^>]+>", " ", get(url).text))
        plain = re.sub(r"\s+", " ", plain)
        m = re.search(r"(\d{1,2})\s+de\s+(enero|febrero|marzo|abril|mayo|junio|julio|agosto|setiembre|septiembre|octubre|noviembre|diciembre)\s+de\s+(\d{4}).{0,350}?(?:Tasa de Política Monetaria|TPM).*?\b(?:en|hasta)\s+([\d.,]+)\s*%", plain, re.I)
        if m:
            months = {"enero":1,"febrero":2,"marzo":3,"abril":4,"mayo":5,"junio":6,"julio":7,"agosto":8,"setiembre":9,"septiembre":9,"octubre":10,"noviembre":11,"diciembre":12}
            date = dt.date(int(m.group(3)), months[m.group(2).lower()], int(m.group(1)))
            save("Uruguay", _embi_number(m.group(4)), date, "BCU · decisión del COPOM", URUGUAY_COPOM_URL)
        if "Uruguay" not in rates:
            url = RATE_SOURCE_URLS["Uruguay"]
            for frame in pd.read_html(io.StringIO(get(url).text)):
                columns = [" ".join(map(str, c)) if isinstance(c, tuple) else str(c) for c in frame.columns]
                rate_col = next((i for i, c in enumerate(columns) if "politica monetaria" in _embi_key(c)), None)
                if rate_col is None or frame.empty:
                    continue
                latest = None
                for _, row in frame.iterrows():
                    value = _embi_number(row.iloc[rate_col]) if rate_col < len(row) else None
                    date = _embi_date(row.iloc[0]) if len(row) else None
                    if value is not None and date and (latest is None or date > latest[0]):
                        latest = (date, value)
                if latest:
                    save("Uruguay", latest[1], latest[0], "BCU · TPM diaria", url)
                    break
    except Exception as e:
        log("rate UY", e)

    # Las economías dolarizadas no fijan una tasa de política monetaria propia.
    return rates


def argentina_dollars():
    """Cotizaciones argentinas actuales; mercado cada 5 minutos + referencia BCRA."""
    quotes = []
    labels = {"BNA": "Banco Nación", "BLUE": "Blue", "OFICIAL": "Oficial", "CCL": "Contado con liquidación",
              "TARJETA": "Tarjeta", "CRIPTO": "Cripto", "MAYORISTA": "Mayorista", "BOLSA": "MEP", "FUTURO": "Futuro"}
    try:
        url = "https://monedapi.ar/api/v2/usd"
        for x in get(url).json():
            origin = str(x.get("origin", "")).upper()
            if origin not in labels:
                continue
            change = x.get("change") or {}
            quotes.append({"name": labels[origin], "buy": num(x.get("buy")), "sell": num(x.get("sell")),
                           "change_pct": num(change.get("percent")), "updated": x.get("lastScrapedAt") or x.get("updatedAt"),
                           "source": "MonedAPI (cotizaciones de mercado; recopilación cada 5 min)",
                           "url": f"https://monedapi.ar/api/v2/usd/{origin.lower()}"})
    except Exception as e:
        log("Argentina FX API", e)
    try:
        url = "https://api.bcra.gob.ar/estadisticascambiarias/v1.0/Cotizaciones"
        payload = get(url).json().get("results", {})
        ref = next((x for x in payload.get("detalle", []) if x.get("codigoMoneda") == "REF"), None)
        if ref and num(ref.get("tipoCotizacion")):
            quotes.insert(0, {"name": "Referencia mayorista BCRA · Com. 3500", "buy": None,
                              "sell": num(ref["tipoCotizacion"]), "change_pct": None,
                              "updated": payload.get("fecha"), "source": "BCRA · API oficial", "url": url})
    except Exception as e:
        log("Argentina BCRA FX", e)
    return {"date": NOW.isoformat(timespec="seconds"), "quotes": quotes,
            "source_note": "El BCRA publica su referencia cambiaria; MEP, CCL, blue y otros son precios de mercado compilados por un proveedor externo."}


def daily_movers(data):
    """Mayores variaciones diarias y titulares fuente; no inventa causas si no hay noticia."""
    candidates = []
    for market in ("merval", "cedears", "us"):
        for item in data.get(market, []) or []:
            change = num(item.get("c"))
            price = num(item.get("l"))
            if change is not None and price is not None:
                candidates.append({"ticker": item.get("t"), "name": item.get("n") or item.get("t"),
                                   "market": market, "change_pct": change, "price": price,
                                   "currency": "ARS" if market in ("merval", "cedears") else "USD",
                                   "sector": item.get("s") or item.get("type") or ""})
    candidates.sort(key=lambda x: abs(x["change_pct"]), reverse=True)
    movers = []
    for asset in candidates[:8]:
        ticker = asset["ticker"]
        search_ticker = f"{ticker}.BA" if asset["market"] == "merval" else ticker
        try:
            payload = get("https://query1.finance.yahoo.com/v1/finance/search", params={"q": search_ticker, "quotesCount": 0, "newsCount": 5}).json()
            news = payload.get("news", [])
            article = next((n for n in news if n.get("title") and n.get("link")), None)
            if article:
                brief = article.get("summary") or article.get("description")
                if isinstance(brief, dict):
                    brief = brief.get("content") or brief.get("summary") or brief.get("snippet")
                if isinstance(brief, str):
                    brief = re.sub(r"\s+", " ", brief).strip()[:500] or None
                else:
                    brief = None
                asset.update({"headline": article["title"], "publisher": article.get("publisher") or "Yahoo Finanzas",
                              "article_url": article["link"],
                              "published": dt.datetime.fromtimestamp(article.get("providerPublishTime", 0), dt.timezone.utc).isoformat() if article.get("providerPublishTime") else None,
                              "summary": brief or "Yahoo Finance no devolvió un resumen del titular; la causa del movimiento queda sin confirmar."})
            else:
                asset.update({"summary": "No apareció un titular reciente verificable para este activo; el motivo del movimiento queda sin confirmar."})
        except Exception as e:
            log("news", ticker, e)
            asset.update({"summary": "No se pudo confirmar una noticia para explicar el movimiento."})
        movers.append(asset)
        time.sleep(0.2)
    return movers


# ---------- Treasuries ----------
def treasuries():
    cols = {"1 Mo": "1M", "2 Mo": "2M", "3 Mo": "3M", "4 Mo": "4M", "6 Mo": "6M", "1 Yr": "1Y",
            "2 Yr": "2Y", "3 Yr": "3Y", "5 Yr": "5Y", "7 Yr": "7Y", "10 Yr": "10Y"}
    frames = []
    for y in (NOW.year, NOW.year - 1):
        u = ("https://home.treasury.gov/resource-center/data-chart-center/interest-rates/daily-treasury-rates.csv/"
             f"{y}/all?type=daily_treasury_yield_curve&field_tdr_date_value={y}&page&_format=csv")
        frames.append(pd.read_csv(io.StringIO(get(u).text)))
    df = pd.concat(frames)
    df["Date"] = pd.to_datetime(df["Date"])
    df = df.sort_values("Date", ascending=False).reset_index(drop=True)
    a, b = df.iloc[0], df.iloc[1]
    rows = [dict(tenor=v, pct=num(a[k]), bps=round(a[k] * 100, 1), chg_bps=round((a[k] - b[k]) * 100, 1)) for k, v in cols.items()]
    return dict(date=str(a["Date"].date()), rows=rows)


# ---------- EMBI y tasas ----------
def embi_rates():
    """Daily EMBI closes plus country policy-rate data."""
    manual = {}
    p = os.path.join(ROOT, "config", "latam_manual.json")
    if os.path.exists(p):
        manual = json.load(open(p, encoding="utf-8"))
    auto_rate = official_policy_rates()
    fx = latam_fx()
    embi_by_country = daily_embi()
    news_by_country = daily_embi_news()
    out = []
    for country, (ccy, rtype) in LATAM.items():
        manual_country = manual.get(country, {})
        # No completar con el snapshot viejo ni con valores manuales sin fecha.
        embi = embi_by_country.get(country)
        rate = auto_rate.get(country) or manual_country.get("rate")
        if not isinstance(rate, dict) or num(rate.get("value")) is None or not rate.get("date"):
            rate = None
        if rate:
            rate = {**rate, "type": rtype}
        notes = {
            "Ecuador": "Economía dolarizada; no fija una TPM propia",
            "El Salvador": "Economía dolarizada; no fija una TPM propia",
            "Panamá": "Economía dolarizada; no fija una TPM propia",
            "Bolivia": "El BCB publica TRe; es una tasa de referencia distinta de una TPM objetivo",
            "Argentina": "No aplica como tasa objetivo: desde abril de 2025 el BCRA dejó de fijar una TPM propia",
            "Chile": "La API oficial requiere BCCH_TOKEN",
            "Honduras": "El BCH no entregó una descarga XLSX válida de la serie TPM",
        }
        note = notes.get(country) if rate is None else None
        if rate is None and note is None:
            note = "Sin observación oficial reciente descargada"
        out.append(dict(country=country, ccy=ccy, fx=fx.get(ccy), embi=embi, rate=rate,
                        news=news_by_country.get(country),
                        rate_source_url=RATE_SOURCE_URLS.get(country), rate_note=note))
    return out

def main():
    old = json.load(open(OUT, encoding="utf-8")) if os.path.exists(OUT) else {}
    data = dict(old)
    blocks = {"eur": fx_eur, "treasuries": treasuries, "latam": embi_rates, "merval": merval,
              "us": us_components, "cedears": byma_cedears, "argentina_dollars": argentina_dollars}
    status = dict(old.get("meta", {}).get("status", {}))
    for k, fn in blocks.items():
        try:
            log("->", k); data[k] = fn(); status[k] = "ok"
        except Exception as e:  # conserva el último dato bueno
            log("ERROR", k, e); status[k] = f"error: {e}"[:200]
    try:
        log("-> fx_pairs")
        data["fx_pairs"] = fx_pairs(data.get("eur", {}))
        status["fx_pairs"] = "ok"
    except Exception as e:
        log("ERROR fx_pairs", e)
        status["fx_pairs"] = f"error: {e}"[:200]
    try:
        log("-> daily_movers")
        data["daily_movers"] = daily_movers(data)
        status["daily_movers"] = f"{len(data['daily_movers'])} activos"
    except Exception as e:
        log("ERROR daily_movers", e)
        status["daily_movers"] = f"error: {e}"[:200]
    latam_rows = data.get("latam", [])
    if isinstance(latam_rows, list):
        embi_count = sum(bool(x.get("embi") and x["embi"].get("bps") is not None) for x in latam_rows)
        rate_count = sum(bool(x.get("rate") and x["rate"].get("value") is not None) for x in latam_rows)
        status["latam"] = f"EMBI {embi_count}/{len(latam_rows)} · tasas {rate_count}/{len(latam_rows)}"
    data["meta"] = dict(generated=NOW.isoformat(timespec="seconds"), status=status, sources={
        "merval": "Yahoo Finance (.BA) · delay ~15-20 min", "cedears": "BYMA Data público · delay ~20 min",
        "us": "Yahoo Finance · delay ~15 min · componentes: Wikipedia (proxy de SPY/QQQ)",
        "eur": "BCE vía Frankfurter · cierre diario (~16:00 CET)", "treasuries": "US Treasury Par Yield Curve · cierre diario",
        "latam_fx": "Yahoo Finance · delay ~15 min",
        "embi": "BCRD (EMBIG) + Monitor de la Economía Argentina (respaldo) + ArgentinaDatos/Ámbito; fecha por país",
        "embi_news": "GDELT DOC · titulares recientes por país; enlace al medio editorial y uso como contexto, no causalidad confirmada",
        "fx_pairs": "Frankfurter · referencia diaria USD/EUR y EUR/USD; Yahoo Finance ARS=X · cierre diario USD/ARS y ARS/USD",
        "rates": "Bancos centrales oficiales: BCB Bolivia (TRe, referencia no equivalente a TPM), Banco Central do Brasil, BCH Honduras (serie XLSX oficial), Banxico, BanRep, BCCR, Banguat, BCRD, BCP, BCRP y BCU; BCCh con token BCCH_TOKEN; países dolarizados y Argentina sin TPM propia vigente; sin completar faltantes con mercado",
        "argentina_dollars": "BCRA (referencia Com. 3500) + MonedAPI (mercado; actualización de proveedor cada 5 minutos)",
        "daily_movers": "Yahoo Finance (cotizaciones y titulares; fuente editorial enlazada por activo)"})
    json.dump(data, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    # histórico liviano: 1 fila por día y país con EMBI
    hist = os.path.join(ROOT, "history", "embi_history.csv")
    os.makedirs(os.path.dirname(hist), exist_ok=True)
    new = not os.path.exists(hist)
    day = NOW.date().isoformat()
    existing = open(hist).read() if not new else ""
    with open(hist, "a", newline="") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["date", "country", "embi_bps", "rate_pct"])
        for r in data.get("latam", []):
            observation_date = (r.get("embi") or {}).get("date")
            if observation_date and f"{observation_date},{r['country']}," not in existing:
                w.writerow([observation_date, r["country"], r["embi"].get("bps"), (r.get("rate") or {}).get("value")])
    log("listo", {k: len(v) for k, v in data.items() if isinstance(v, list)})


if __name__ == "__main__":
    requests.packages.urllib3.disable_warnings()
    main()



