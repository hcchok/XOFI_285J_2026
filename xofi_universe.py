"""
XOFI Branch-A universe selection.
Reads the downloaded-ticker workbook (green fill == completed download), classifies
names, and emits a LOCKED universe config for the cross-impact / lead-lag network build.

Design choices (see spec v0.2 §14 Gate B, §16):
  - US-PRIMARY common stock only in the panel  (LOBSTER is single-venue NASDAQ;
    foreign-primary ADRs are follower-venue quotes -> caveated nodes, never in the factor).
  - ETFs / leveraged-single-stock products excluded from the equity panel.
    SPY / QQQ are retained separately as FACTOR PROXIES only.
  - Universe is config-driven: flip MODE between 'multi_sector' (recommended, no new
    downloads) and 'semis_only' (needs the missing core semis pulled first).

Nothing here is sector-label-dependent for the network build: community detection
DISCOVERS communities; the sector tags below are a VALIDATION overlay only
(do detected communities align with known sectors?). Tags are supplied only where
high-confidence; everything else is 'UNLABELED' -> fill from your GICS source before
the validation step. Do NOT trust labels guessed from memory.
"""
from __future__ import annotations
import json
from openpyxl import load_workbook

GREEN = "FF00FF00"   # completed download
YELLOW = "FFFFFF00"  # in-progress

# ---- curated, high-confidence classification of the green set --------------------
# Foreign-primary ADRs that LOOK like semis: keep as caveated nodes, NEVER in factor.
ADR_CAVEAT = {"ASML", "NVMI", "TSEM"}

# Index / bond / leveraged / inverse / single-stock ETFs: exclude from equity panel.
# SPY/QQQ are pulled OUT of this set below and used as factor proxies.
ETF_EXCLUDE = {
    "SPY", "QQQ", "MCHI", "ACWX", "BND", "IEI", "IGF", "IGIB", "IUSB", "PFF",
    "VGIT", "VMBS", "VTIP", "VWOB", "VYMI", "SCZ", "SDVY", "KBWB", "QTUM", "RING",
    "VCLT", "WCLD", "MUU", "TSLQ", "MSTX", "TSMX",
}
FACTOR_PROXY_ETFS = {"SPY", "QQQ"}  # market / large-cap-tech factor proxies

# Warrants / units / obvious non-common-stock, and one of each dual-class pair
# (keep the more-liquid line; drop the duplicate to avoid a mechanical lead-lag edge
#  between two share classes of the SAME issuer).
OTHER_EXCLUDE = {"RGTIW"}                      # Rigetti warrant
DUALCLASS_DROP = {"GOOG"}                      # keep GOOGL; drop GOOG (same issuer)

# US-primary semis sub-sector taxonomy (validation overlay; extend if you pull more).
SEMIS_SUBSECTOR = {
    "NVDA": "fabless", "AMD": "fabless", "AVGO": "fabless", "QCOM": "fabless",
    "INTC": "idm", "MU": "memory",
    "CDNS": "eda",
    "FORM": "semicap_test", "AEHR": "semicap_test", "VECO": "semicap_equip",
    "AEIS": "semicap_power", "SKYT": "foundry_us", "SMTC": "analog",
    "OLED": "display_materials",
}
SEMIS_US = set(SEMIS_SUBSECTOR)               # 14 US-primary semis in the green set
SEMIS_MISSING_CORE = [  # NASDAQ-primary semis you would need to PULL for semis_only
    "AMAT", "LRCX", "KLAC", "SNPS", "TXN", "ADI", "MCHP", "ON", "MRVL", "QRVO",
    "SWKS", "LSCC", "RMBS", "TER", "ENTG", "COHR", "POWI", "SLAB", "MPWR", "CRUS",
    "AMKR", "ACLS", "UCTT", "PLAB", "SITM", "WOLF", "ONTO", "CAMT",
]


def read_green(path: str):
    wb = load_workbook(path)
    ws = wb[wb.sheetnames[0]]
    rows = []
    for r in range(2, ws.max_row + 1):
        c = ws.cell(row=r, column=1)
        if not c.value:
            continue
        fill = c.fill
        fg = fill.fgColor.rgb if (fill and fill.patternType) else None
        rows.append({
            "ticker": str(c.value).strip().upper(),
            "score": ws.cell(row=r, column=3).value,
            "bucket": ws.cell(row=r, column=4).value,
            "downloaded": fg == GREEN,
            "in_progress": fg == YELLOW,
        })
    return rows


def build_universe(path: str, mode: str = "multi_sector", n_target: int | None = None):
    """
    mode='multi_sector' : all green US-primary common stocks (ETFs/ADRs removed),
                          ranked by liquidity proxy (bucket, then score). RECOMMENDED.
    mode='semis_only'   : only the 14 US-primary semis in green (+ pull-list flagged).
    n_target            : optional cap on panel size (None = keep all eligible).
    NOTE: 'score'/'bucket' semantics are the user's own ranking columns -- confirm what
          they encode (liquidity? selection score?) before treating as a hard liquidity sort.
    """
    rows = read_green(path)
    green = [x for x in rows if x["downloaded"]]

    def eligible(t):
        return (t not in ETF_EXCLUDE) and (t not in ADR_CAVEAT) \
            and (t not in OTHER_EXCLUDE) and (t not in DUALCLASS_DROP)

    panel, caveat, excluded = [], [], []
    for x in green:
        t = x["ticker"]
        if t in ADR_CAVEAT:
            caveat.append(x)
        elif t in ETF_EXCLUDE:
            excluded.append(x)
        elif t in OTHER_EXCLUDE or t in DUALCLASS_DROP:
            excluded.append(x)
        else:
            panel.append(x)

    if mode == "semis_only":
        panel = [x for x in panel if x["ticker"] in SEMIS_US]

    # liquidity proxy ranking: bucket ascending (1 = top tier), then score descending.
    panel.sort(key=lambda x: (x["bucket"] if x["bucket"] is not None else 99,
                              -(x["score"] or 0.0)))
    if n_target:
        panel = panel[:n_target]

    panel_tk = [x["ticker"] for x in panel]
    # factor proxies that are present
    factor_proxies = sorted({t for t in FACTOR_PROXY_ETFS
                             if any(r["ticker"] == t and r["downloaded"] for r in rows)})
    # leave-one-out OFI factor will be built FROM panel names at runtime; ADRs excluded.
    cfg = {
        "mode": mode,
        "panel": panel_tk,
        "n_panel": len(panel_tk),
        "adr_caveat_nodes": sorted(x["ticker"] for x in caveat),
        "etf_excluded": sorted(x["ticker"] for x in excluded),
        "factor_proxy_etfs": factor_proxies,
        "semis_subsector": {t: SEMIS_SUBSECTOR[t] for t in panel_tk if t in SEMIS_SUBSECTOR},
        "pull_list_for_semis_only": SEMIS_MISSING_CORE if mode == "semis_only" else [],
        "validation_label_pending": sorted(t for t in panel_tk if t not in SEMIS_SUBSECTOR),
    }
    return cfg


if __name__ == "__main__":
    def liquidity_screen(panel: list[str], adv_dollar: dict[str, float], top_n: int):
        """Rank the cleaned panel by REALIZED dollar ADV (computed from your loaded tick
        data), keep top_n. Use THIS, not the sheet's bucket/score, to size the panel --
        bucket/score demonstrably buries the mega-caps. adv_dollar: {ticker: $ADV}."""
        ranked = sorted((t for t in panel if t in adv_dollar),
                        key=lambda t: -adv_dollar[t])
        return ranked[:top_n]


if __name__ == "__main__":
    XLSX = "/Users/hongussy/Desktop/QuantFinance/Math285J/NASDAQDOWNLOADEDTICKERS.xlsx"
    # Emit the CLEANED eligible sets (no liquidity cap here -- apply liquidity_screen()
    # once ADV is known). bucket/score are NOT a reliable liquidity sort.
    for mode in ("semis_only", "multi_sector"):
        cfg = build_universe(XLSX, mode=mode, n_target=None)
        print(f"\n=== MODE = {mode} | eligible n = {cfg['n_panel']} ===")
        semis_in = [t for t in cfg["panel"] if t in SEMIS_SUBSECTOR]
        print(f"semis sub-community ({len(semis_in)}):", semis_in)
        print("ADR caveat nodes:", cfg["adr_caveat_nodes"])
        print("factor proxy ETFs:", cfg["factor_proxy_etfs"])
        if cfg["pull_list_for_semis_only"]:
            print("PULL these for a credible semis-only network:",
                  cfg["pull_list_for_semis_only"])
        with open(f"/Users/hongussy/Desktop/QuantFinance/Math285J/universe_{mode}.json", "w") as f:
            json.dump(cfg, f, indent=2)
    print("\nNEXT: apply liquidity_screen(panel, adv_dollar, top_n) on your loaded data, "
          "then freeze the JSON. For multi_sector, target ~40-60 by ADV.")
