"""기업 프로필 수집 (python -m collector.run --mode profiles).

호출 예산(config.DART_RUN_BUDGET) 안에서 우선순위 순으로 채우고, 다 못 하면 다음 실행에서 이어간다.
저장 위치
  data/ref/listed.json      KIND 상장사 목록 (업종·주요제품)
  data/ref/corpcodes.json   종목코드 → DART 고유번호
  data/ref/prices.json      종가·시가총액 (공공데이터포털, 활용신청 필요)
  data/ref/company_info.json 기업개황 (법인등록번호·업종코드·대표 등)
  data/fin/multi.json       상장사 전체 주요계정 (peer 비교용)
  data/co/{고유번호}.json    조달 대상 회사 상세 (사업내용·재무 세부·주주·자기주식)
  data/ref/bond_docs.json   공모채 증권신고서에서 뽑은 수요예측일
"""
import logging
import re
import time
from datetime import date, timedelta

from . import config, docparse
from .dart import DartBudgetExceeded, DartError, DartQuotaExceeded
from .normalize import num
from .datagokr import redact
from .refdata import StockPriceError, kind_listed, stock_prices, update_price_history, update_px
from .store import dump_json, load_json, now_kst

log = logging.getLogger("profiles")


def ymd(d):
    return d.strftime("%Y%m%d")


def _stale(stamp, days):
    if not stamp:
        return True
    try:
        return (now_kst().date() - date.fromisoformat(stamp[:10])).days >= days
    except ValueError:
        return True


# ── 보고 기간 판단 ──
def latest_periods(today):
    """(연간 사업연도, [(연도, 보고서코드), ...] 최근 분기→과거 순)"""
    y = today.year
    annual = y - 1 if today >= date(y, 4, 5) else y - 2
    interim = []
    if today >= date(y, 11, 20):
        interim.append((y, "11014"))
    if today >= date(y, 8, 20):
        interim.append((y, "11012"))
    if today >= date(y, 5, 20):
        interim.append((y, "11013"))
    return annual, interim


# ── 주요계정 (다중회사) ──
def parse_multi(rows):
    """fnlttMultiAcnt 행들 → {종목코드: {"fs": CFS|OFS, "dt": 기준일, "cur": {...}, "prev": {...}, "prev2": {...}}}"""
    by = {}
    for r in rows:
        code = (r.get("stock_code") or "").strip()
        key = config.MULTI_ACCOUNTS.get((r.get("account_nm") or "").strip())
        if not code or not key:
            continue
        fs = r.get("fs_div")
        slot = by.setdefault(code, {}).setdefault(fs, {"cur": {}, "prev": {}, "prev2": {}, "dt": r.get("thstrm_dt")})
        is_flow = r.get("sj_div") == "IS"
        cur = num(r.get("thstrm_add_amount")) if is_flow and r.get("thstrm_add_amount") not in (None, "", "-") else num(r.get("thstrm_amount"))
        prev = num(r.get("frmtrm_add_amount")) if is_flow and r.get("frmtrm_add_amount") not in (None, "", "-") else num(r.get("frmtrm_amount"))
        for k, v in (("cur", cur), ("prev", prev), ("prev2", num(r.get("bfefrmtrm_amount")))):
            if v is not None and key not in slot[k]:
                slot[k][key] = v
    out = {}
    for code, fss in by.items():
        fs = "CFS" if "CFS" in fss and fss["CFS"]["cur"] else "OFS"
        if fs in fss:
            out[code] = {"fs": fs, **fss[fs]}
    return out


def refresh_multi(dart, corpcodes, fin, today):
    annual, interim = latest_periods(today)
    codes = sorted({v for v in corpcodes.values() if v})
    stamp_key = f"{annual}|{interim[0] if interim else ''}"
    if fin.get("stamp_key") == stamp_key and not _stale(fin.get("updated"), 7):
        return fin
    fin = {"stamp_key": stamp_key, "updated": now_kst().isoformat(timespec="minutes"), "annual_year": annual,
           "annual": {}, "interim": {}, "interim_period": None}
    for i in range(0, len(codes), 100):
        chunk = codes[i:i + 100]
        fin["annual"].update(parse_multi(dart.multi_accounts(chunk, annual, "11011")))
    for (y, rc) in interim:
        got = {}
        for i in range(0, len(codes), 100):
            got.update(parse_multi(dart.multi_accounts(codes[i:i + 100], y, rc)))
        if len(got) > 200:   # 해당 분기 보고서가 충분히 나왔을 때만 채택
            fin["interim"] = got
            fin["interim_period"] = f"{y} {config.REPORT_CODES[rc]}"
            break
    log.info("주요계정: 연간 %s곳, 분기 %s곳 (%s)", len(fin["annual"]), len(fin["interim"]), fin["interim_period"])
    return fin


# ── 전체 재무제표에서 세부 항목 ──
DEBT_KEYS = ("차입금", "사채", "유동성장기부채", "상환우선주부채", "리스부채")
DEBT_SKIP = ("할인", "할증", "조정", "이자", "미지급", "파생", "전환권", "상환권", "증가", "감소", "상환", "발행")


DEP_IDS = {"ifrs-full_AdjustmentsForDepreciationExpense", "ifrs-full_AdjustmentsForAmortisationExpense",
           "ifrs-full_AdjustmentsForDepreciationAndAmortisationExpense",
           "ifrs-full_AdjustmentsForDepreciationAndAmortisationExpenseAndImpairmentLossReversalOfImpairmentLossRecognisedInProfitOrLoss"}
DEP_SKIP = ("환입", "처분", "손상", "상각후원가", "대손", "할인", "할증", "사채", "이연", "충당")


def _dep_amort(lines):
    """현금흐름표 조정 항목의 상각비 줄들 → (감가상각비, 무형자산상각비). 합계 줄이 있으면 그것만 쓴다."""
    combo = [v for a, n, v in lines if ("감가" in n and ("무형" in n or "상각비" in n.replace("감가상각비", ""))) or "AndAmortisation" in a]
    if combo:
        return abs(combo[0]), 0
    dep = sum(abs(v) for a, n, v in lines if "감가" in n or "Depreciation" in a or ("사용권" in n) or ("투자부동산" in n))
    amort = sum(abs(v) for a, n, v in lines if ("무형" in n or "Amortisation" in a) and "감가" not in n)
    return dep, amort


def fill_dep_from_notes(fa, main):
    """재무제표 API에 상각비 조정 항목이 없으면 사업보고서 주석에서 보충 (합리성 검사 통과 시)."""
    if not fa or fa.get("dep") or fa.get("amort") or not main:
        return
    got = docparse.dep_from_notes(main)
    if not got:
        return
    d, a = got
    rev = fa.get("revenue") or 0
    if 0 < d + a and (not rev or d + a < rev * 0.8):
        if d:
            fa["dep"] = d
        if a:
            fa["amort"] = a
        fa["dep_src"] = "notes"


def fs_detail(rows):
    out = {}
    dep_lines = []
    debt_names = set()
    debt = 0
    debt_prev = [0, 0]      # 전기, 전전기 (연간 보고서의 비교 기간)
    has_prev = [False, False]
    for r in rows:
        sj, aid, nm = r.get("sj_div"), r.get("account_id") or "", (r.get("account_nm") or "").replace(" ", "")
        v = num(r.get("thstrm_add_amount")) if sj in ("IS", "CIS") and r.get("thstrm_add_amount") not in (None, "", "-") \
            else num(r.get("thstrm_amount"))
        if v is None:
            continue
        if sj == "BS":
            if aid == "ifrs-full_CashAndCashEquivalents" and "cash" not in out:
                out["cash"] = v
            elif ("ShorttermDeposits" in aid or nm == "단기금융상품") and "st_deposits" not in out:
                out["st_deposits"] = v
            elif aid == "ifrs-full_CurrentAssets" or nm == "유동자산":
                out.setdefault("cur_assets", v)
            elif aid == "ifrs-full_CurrentLiabilities" or nm == "유동부채":
                out.setdefault("cur_liab", v)
            elif aid == "ifrs-full_Assets":
                out.setdefault("assets", v)
            elif aid == "ifrs-full_Liabilities":
                out.setdefault("liab", v)
            elif aid == "ifrs-full_Equity":
                out.setdefault("equity", v)
            elif aid == "ifrs-full_IssuedCapital":
                out.setdefault("capital", v)
            elif any(k in nm for k in DEBT_KEYS) and not any(k in nm for k in DEBT_SKIP) and nm not in debt_names:
                debt_names.add(nm)
                debt += v
                for i, f in enumerate(("frmtrm_amount", "bfefrmtrm_amount")):
                    pv = num(r.get(f))
                    if pv is not None:
                        debt_prev[i] += pv
                        has_prev[i] = True
        elif sj in ("IS", "CIS"):
            if aid in ("ifrs-full_Revenue",) or nm in ("매출액", "매출", "수익(매출액)", "영업수익", "매출액(주석)"):
                out.setdefault("revenue", v)
            elif aid == "dart_OperatingIncomeLoss" or nm.startswith("영업이익"):
                out.setdefault("op", v)
            elif aid == "ifrs-full_FinanceCosts" or nm in ("금융원가", "금융비용"):
                out.setdefault("fin_cost", v)
            elif nm in ("이자비용",):
                out.setdefault("interest", v)
            elif aid == "ifrs-full_ProfitLoss" or nm.startswith("당기순이익"):
                out.setdefault("ni", v)
        elif sj == "CF":
            if aid == "ifrs-full_CashFlowsFromUsedInOperatingActivities":
                out.setdefault("ocf", v)
            elif ("상각" in nm or aid in DEP_IDS) and not any(x in nm for x in DEP_SKIP) and v is not None:
                dep_lines.append((aid, nm, v))
            elif aid == "ifrs-full_PurchaseOfPropertyPlantAndEquipment" or nm.startswith("유형자산의취득"):
                out.setdefault("capex", abs(v))
            elif aid.startswith("ifrs-full_InterestPaid") or nm in ("이자의지급", "이자지급", "이자의지급(영업)", "이자지급액"):
                out["interest_paid"] = out.get("interest_paid", 0) + abs(v)
    if dep_lines:
        d, a = _dep_amort(dep_lines)
        if d:
            out["dep"] = d
        if a:
            out["amort"] = a
    if debt_names:
        out["debt"] = debt
        out["debt_items"] = sorted(debt_names)
        out["debt_hist"] = [debt_prev[1] if has_prev[1] else None, debt_prev[0] if has_prev[0] else None, debt]
    return out


PROFILE_VERSION = 4   # 추출 규칙이 바뀌면 올린다 → 기존 프로필을 다음 실행 때 다시 만든다


def _pct(v):
    try:
        return float(str(v or "0").replace(",", "").replace("%", "").strip() or 0)
    except ValueError:      # '-' 등
        return 0.0


def holders(rows):
    common = [r for r in rows if any(k in (r.get("stock_knd") or "") for k in ("보통", "의결권")) or not r.get("stock_knd")]
    if not common and rows:   # 주식 종류 표기가 회사마다 달라 못 찾으면 가장 많이 나온 종류로
        from collections import Counter
        kind = Counter(r.get("stock_knd") for r in rows).most_common(1)[0][0]
        common = [r for r in rows if r.get("stock_knd") == kind]
    total = next((r for r in common if (r.get("nm") or "").replace(" ", "") in ("계", "합계", "총계")), None)
    people = [r for r in common if r is not total and (r.get("nm") or "").replace(" ", "") not in ("계", "합계", "총계")]
    top = sorted(people, key=lambda r: -(num(r.get("trmend_posesn_stock_co")) or 0))[:6]
    out = {"top": [{"name": r.get("nm"), "relation": r.get("relate"),
                    "pct": _pct(r.get("trmend_posesn_stock_qota_rt")),
                    "shares": num(r.get("trmend_posesn_stock_co"))} for r in top]}
    if total and _pct(total.get("trmend_posesn_stock_qota_rt")):
        out["total_pct"] = _pct(total.get("trmend_posesn_stock_qota_rt"))
    if "total_pct" not in out and people:
        out["total_pct"] = round(sum(x["pct"] for x in out["top"]), 2)
    if rows:
        out["as_of"] = rows[0].get("stlm_dt")
    return out


def treasury_common(rows):
    for r in rows:
        if "보통" in (r.get("stock_knd") or "") and (r.get("acqs_mth1") or "").replace(" ", "") == "총계":
            return num(r.get("trmend_qy")) or 0
    return None


REPORT_RE = re.compile(r"(사업보고서|반기보고서|분기보고서)\s*\((\d{4})\.(\d{2})\)")


def classify_report(nm):
    m = REPORT_RE.search(nm or "")
    if not m:
        return None
    kind, y, mo = m.group(1), int(m.group(2)), int(m.group(3))
    if kind == "사업보고서":
        return (y, "11011")
    if kind == "반기보고서":
        return (y, "11012")
    return (y, "11013" if mo <= 4 else "11014")


AUDIT_RE = re.compile(r"감사보고서\s*\((\d{4})\.(\d{2})\)")


def audit_profile(dart, corp_code, prof, today):
    """사업보고서가 없는 회사(사모채만 낸 비상장사 등): 최근 감사보고서에서 재무·회사 개요를 채운다."""
    try:
        fl = dart.audit_reports(corp_code, (today - timedelta(days=550)).strftime("%Y%m%d"), today.strftime("%Y%m%d"))
    except DartError as e:
        log.warning("감사보고서 목록 실패 %s: %s", corp_code, e)
        return
    cands = [r for r in fl if AUDIT_RE.search(r["report_nm"]) and "연결" not in r["report_nm"]]
    if not cands:
        return
    rep = max(cands, key=lambda r: (AUDIT_RE.search(r["report_nm"]).group(1), r["rcept_no"]))
    if prof.get("annual_rcept") == rep["rcept_no"] and prof.get("fs_annual"):
        return
    try:
        docs = dart.document(rep["rcept_no"])
    except (DartError, ValueError) as e:
        log.warning("감사보고서 원문 실패 %s: %s", corp_code, e)
        return
    main = max(docs.values(), key=len) if docs else ""
    rows = docparse.audit_rows(main)
    y = AUDIT_RE.search(rep["report_nm"]).group(1)
    fd = fs_detail(rows) if rows else {}
    if fd.get("assets") or fd.get("revenue"):
        prof["fs_annual"] = {"period": f"{y} 연간", "fs": "OFS", "src": "감사보고서", **fd}
    ov = docparse.audit_overview(main)
    if ov:
        prof["business"] = {"overview": ov}
        prof["biz_raw"] = {"overview": ov}
    prof["annual_rcept"], prof["annual_name"] = rep["rcept_no"], rep["report_nm"]
    prof["audit_only"] = True


def build_profile(dart, corp_code, old, today):
    """회사 1곳 프로필 갱신. 바뀐 정기보고서가 없으면 목록 조회 1회로 끝난다."""
    reports = dart.periodic_reports(corp_code, ymd(today - timedelta(days=550)), ymd(today))
    reports = [r for r in reports if classify_report(r.get("report_nm"))]
    reports.sort(key=lambda r: r["rcept_no"], reverse=True)
    prof = dict(old or {})
    if prof.get("pv") != PROFILE_VERSION:      # 규칙이 바뀌었으면 원문·재무를 다시 읽는다
        prof.pop("annual_rcept", None)
        prof.pop("latest_rcept", None)
    prof["pv"] = PROFILE_VERSION
    prof["corp_code"] = corp_code
    prof["checked"] = now_kst().isoformat(timespec="minutes")
    if not reports:
        prof["no_periodic"] = True
        audit_profile(dart, corp_code, prof, today)
        return prof
    prof.pop("no_periodic", None)
    _rank = {"11013": 1, "11012": 2, "11014": 3, "11011": 4}
    latest = max(reports, key=lambda r: ((classify_report(r["report_nm"]) or (0, ""))[0],
                                         _rank.get((classify_report(r["report_nm"]) or (0, ""))[1], 0), r["rcept_no"]))
    # 최근 접수순이라 옛 연도의 정정 보고서가 앞에 올 수 있다 → 가장 최근 회계연도의 사업보고서를 고른다
    annuals = [r for r in reports if "사업보고서" in r["report_nm"]]
    annual = max(annuals, key=lambda r: ((classify_report(r["report_nm"]) or (0,))[0], r["rcept_no"]), default=None)
    ly, lrc = classify_report(latest["report_nm"])

    if annual and (prof.get("annual_rcept") != annual["rcept_no"] or not prof.get("business")):
        ay, _ = classify_report(annual["report_nm"])
        main = ""
        # [첨부정정]·[기재정정] 본문에는 사업의 내용이 빠진 경우가 많다 → 같은 연도의 원본 보고서로 내려가며 찾는다
        same = [r for r in reports if "사업보고서" in r["report_nm"] and (classify_report(r["report_nm"]) or (0,))[0] == ay][:4]
        for cand in same:
            try:
                docs = dart.document(cand["rcept_no"])
                # 대기업은 첨부 감사보고서가 본문보다 길 수 있다 → 길이순으로 보되 '사업의 내용'이 나오는 파일을 쓴다
                body, biz = "", None
                for b_ in sorted(docs.values(), key=len, reverse=True) if docs else []:
                    biz = docparse.annual_business(b_)
                    body = body or b_
                    if biz:
                        body = b_
                        break
            except (DartError, ValueError) as e:
                log.warning("사업보고서 원문 실패 %s: %s", corp_code, e)
                continue
            main = main or body
            if biz:
                main = body
                prof["business"] = biz
                prof["biz_raw"] = docparse.business_raw(body)   # AI 요약 재료 (사이트에는 내보내지 않음)
                break
        else:
            prof["business"] = prof.get("business") or {}
            prof["biz_retry"] = True     # 원본까지 봐도 없으면 다시 시도하지 않는다
        prof["bv"] = BIZ_VERSION
        rows, fs = dart.full_statements(corp_code, ay, "11011")
        prof["fs_annual"] = {"period": f"{ay} 연간", "fs": fs, **fs_detail(rows)} if rows else {}
        fill_dep_from_notes(prof["fs_annual"], main)
        prof["annual_rcept"] = annual["rcept_no"]
        prof["annual_name"] = annual["report_nm"]

    if prof.get("latest_rcept") != latest["rcept_no"]:
        if lrc != "11011":
            rows, fs = dart.full_statements(corp_code, ly, lrc)
            prof["fs_interim"] = {"period": f"{ly} {config.REPORT_CODES[lrc]}", "fs": fs, **fs_detail(rows)} if rows else {}
        else:
            prof.pop("fs_interim", None)
        prof["holders"] = holders(dart.shareholders(corp_code, ly, lrc))
        tq = treasury_common(dart.treasury(corp_code, ly, lrc))
        if tq is None and lrc != "11011" and annual:
            ay, _ = classify_report(annual["report_nm"])
            tq = treasury_common(dart.treasury(corp_code, ay, "11011"))
        prof["treasury_shares"] = tq
        prof["latest_rcept"] = latest["rcept_no"]
        prof["latest_name"] = latest["report_nm"]
    return prof


# ── 대상 회사 고르기 ──
def read_watchlist():
    import os
    p = os.path.join(config.ROOT, config.WATCHLIST_FILE)
    try:
        with open(p, encoding="utf-8") as f:
            return [ln.split("#")[0].strip() for ln in f if ln.split("#")[0].strip()]
    except FileNotFoundError:
        return []


def resolve_watchlist(items, listed, corpcodes):
    name_to_code = {}
    for code, v in listed.items():
        name_to_code.setdefault(v["name"].replace(" ", ""), code)
    out = []
    for it in items:
        key = it.replace(" ", "")
        if re.fullmatch(r"\d{8}", key):
            out.append(key)
        elif key.upper().zfill(6) in corpcodes:
            out.append(corpcodes[key.upper().zfill(6)])
        elif key in name_to_code and name_to_code[key] in corpcodes:
            out.append(corpcodes[name_to_code[key]])
        else:
            log.warning("관심 회사 '%s'를 찾지 못함 (상장사 이름·종목코드·고유번호 8자리로 적어주세요)", it)
    return out


def norm_corp(n):
    n = re.sub(r"\(주\)|㈜|주식회사|\(株\)|\s", "", n or "")
    return n.upper()


def match_crno(dart, records, info, today, cap=500):
    """예탁원·금융위 자료처럼 법인등록번호만 있는 발행사(비상장 포함)를 이름으로 DART 고유번호에 잇는다.
    후보의 기업개황 법인등록번호가 같을 때만 연결 (오연결 방지). 확인한 이름은 기억해 다시 조회하지 않는다."""
    names = load_json("ref/corpnames.json", {})
    if not names:
        return 0
    jur = {v.get("jurir_no") for v in info.values() if v.get("jurir_no")}
    tried = load_json("ref/crno_tried.json", {})
    cutoff = (today - timedelta(days=config.PROFILE_TARGET_DAYS)).isoformat()
    want = {}
    for r in records.values():
        cr = r.get("crno")
        d = r.get("board_dt") or r.get("sub_dt") or r.get("issue_dt") or r.get("rcept_dt") or ""
        if cr and not r.get("corp_code") and cr not in jur and cr not in tried and d >= cutoff:
            nm = r.get("issuer") or r.get("corp_name")
            if nm and (cr not in want or d > want[cr][1]):
                want[cr] = (nm, d)
    n = calls = 0
    for cr, (nm, _) in sorted(want.items(), key=lambda x: x[1][1], reverse=True):
        if calls >= cap:
            break
        cands = names.get(norm_corp(nm), [])[:3]
        hit = None
        for cc in cands:
            if cc in info:
                if info[cc].get("jurir_no") == cr:
                    hit = cc
                continue
            calls += 1
            c = dart.company(cc)
            info[cc] = {k: c.get(k) for k in ("corp_name", "stock_name", "stock_code", "ceo_nm", "corp_cls",
                                               "jurir_no", "adres", "hm_url", "induty_code", "est_dt", "acc_mt")}
            info[cc]["checked"] = now_kst().isoformat(timespec="minutes")
            if c.get("jurir_no") == cr:
                hit = cc
                break
        if hit:
            n += 1
        else:
            tried[cr] = today.isoformat()
    dump_json("ref/crno_tried.json", tried, indent=None)
    dump_json("ref/company_info.json", info)
    return n


BIZ_VERSION = 2  # 사업의 내용 파일 고르는 방식 (2: 첨부 감사보고서보다 짧은 본문도 찾음)


def listed_codes(listed, corpcodes):
    return [corpcodes[s_] for s_ in listed if s_ in corpcodes]


def pick_targets(records, info, watch, today, listed=()):
    """[(우선순위키, corp_code)] — 최근 조달이 있는 회사부터"""
    cutoff = (today - timedelta(days=config.PROFILE_TARGET_DAYS)).isoformat()
    jur = {v.get("jurir_no"): k for k, v in info.items() if v.get("jurir_no")}
    last = {}
    for r in records.values():
        cc = r.get("corp_code") or jur.get(r.get("crno"))
        d = r.get("board_dt") or r.get("sub_dt") or r.get("issue_dt") or r.get("rcept_dt") or ""
        if cc and d >= cutoff and d > last.get(cc, ""):
            last[cc] = d
    for cc in listed:       # 조달 이력이 없는 상장사도 맨 뒤에 (조달 제안 보고서의 '회사 한눈에'용)
        last.setdefault(cc, "0000")
    for cc in watch:
        last[cc] = "9999"   # 관심 회사는 맨 앞
    return [cc for cc, _ in sorted(last.items(), key=lambda x: x[1], reverse=True)]


def parallel(items, fn, workers=None):
    """items를 여러 스레드로 처리하며 결과를 내보낸다. 예산·한도 초과가 나면 남은 일을 멈추고 그 예외를 다시 던진다."""
    from concurrent.futures import ThreadPoolExecutor, as_completed
    stop = []

    def wrap(x):
        if stop:
            return None
        try:
            return fn(x)
        except (DartBudgetExceeded, DartQuotaExceeded) as e:
            stop.append(e)
            return None
        except Exception:  # noqa: BLE001 — 한 회사의 이상한 데이터 때문에 전체가 멈추지 않게
            log.exception("개별 처리 실패: %s", str(x)[:40])
            return None
    with ThreadPoolExecutor(max_workers=workers or config.PROFILE_WORKERS) as ex:
        futs = [ex.submit(wrap, x) for x in items]
        for f in as_completed(futs):
            res = f.result()
            if res is not None:
                yield res
    if stop:
        raise stop[0]


# ── 실행 ──
def run(dart, store, today=None):
    today = today or now_kst().date()
    dart.budget = dart.calls + config.DART_RUN_BUDGET
    dart.deadline = time.time() + config.PROFILE_TIME_BUDGET_MIN * 60
    diag = store.diag.setdefault("profiles", {})
    diag.clear()
    diag["run"] = now_kst().isoformat(timespec="minutes")

    # 1) 상장사 목록
    listed = load_json("ref/listed.json", {})
    try:
        new = kind_listed()
        if len(new) >= config.KIND_MIN_ROWS:
            listed = new
            dump_json("ref/listed.json", listed)
        diag["listed"] = len(listed)
    except Exception as e:  # noqa: BLE001
        diag["listed_error"] = redact(e)[:300]
        log.warning("KIND 목록 실패: %s", e)

    # 2) 종목코드 → 고유번호
    cc = load_json("ref/corpcodes.json", {})
    if not cc.get("map") or _stale(cc.get("updated"), 7) or not load_json("ref/corpnames.json", {}):
        try:
            rows = dart.corp_codes()
            names = {}
            for r in rows:
                names.setdefault(norm_corp(r["corp_name"]), []).append(r["corp_code"])
            cc = {"updated": now_kst().isoformat(timespec="minutes"),
                  "map": {r["stock_code"]: r["corp_code"] for r in rows if r["stock_code"]}}
            dump_json("ref/corpnames.json", names, indent=None)   # 비상장사 포함 이름 → 고유번호
            dump_json("ref/corpcodes.json", cc)
        except (DartError, DartBudgetExceeded) as e:
            diag["corpcode_error"] = redact(e)[:200]
    corpcodes = cc.get("map", {})
    listed_cc = {code: corpcodes[code] for code in listed if code in corpcodes}

    # 3) 주가·시가총액 (활용신청 안 돼 있으면 건너뜀)
    try:
        bas, prices = stock_prices(today)
        if prices:
            dump_json("ref/prices.json", {"date": bas, "prices": prices}, indent=None)
        diag["prices"] = len(prices)
        ph, n = update_price_history(load_json("ref/price_hist.json", {}), today, (bas, prices) if prices else None)
        dump_json("ref/price_hist.json", ph, indent=None)
        diag["price_hist_days"], diag["price_hist_fetched"] = len(ph["dates"]), n
        diag["px_fetched"] = update_px(today, (bas, prices) if prices else None, max_fetch=60)
        from .refdata import update_short_lnb
        diag["short_lnb"] = update_short_lnb(today, max_fetch=20)
    except StockPriceError as e:
        diag["prices_error"] = redact(e)[:300]
    except Exception as e:  # noqa: BLE001
        diag["prices_error"] = redact(e)[:300]

    info = load_json("ref/company_info.json", {})
    try:
        # 4) 상장사 전체 주요계정 (100곳씩 묶어 조회 → 수십 회)
        fin = load_json("fin/multi.json", {})
        fin = refresh_multi(dart, listed_cc, fin, today)
        dump_json("fin/multi.json", fin, indent=None)

        bond_doc_step(dart, store, today, diag)
        mezz_step(dart, store, today, diag)
        rights_step(dart, store, today, diag, max_docs=60)
        from .market import mezz_events_step
        mezz_events_step(dart, store, today, diag, max_docs=150)

        # 6) 조달 대상 회사 상세 (병렬)
        t0 = time.time()
        watch = resolve_watchlist(read_watchlist(), listed, corpcodes)
        diag["crno_matched"] = match_crno(dart, store.records, info, today)
        targets = pick_targets(store.records, info, watch, today, listed_codes(listed, corpcodes))
        diag["targets"] = len(targets)
        todo = []
        for corp in targets:
            old = load_json(f"co/{corp}.json", None)
            if old and old.get("pv") == PROFILE_VERSION and not _stale(old.get("checked"), config.PROFILE_RECHECK_DAYS) \
                    and (old.get("business") or not old.get("annual_name") or (old.get("biz_retry") and old.get("bv") == BIZ_VERSION)):
                continue
            todo.append((corp, old))
        diag["profiles_fresh"] = len(targets) - len(todo)

        def profile_job(item):
            corp, old = item
            if not info.get(corp) or _stale(info[corp].get("checked"), config.COMPANY_INFO_RECHECK_DAYS):
                c = dart.company(corp)
                info[corp] = {k: c.get(k) for k in ("corp_name", "stock_name", "stock_code", "ceo_nm", "corp_cls",
                                                     "jurir_no", "adres", "hm_url", "induty_code", "est_dt", "acc_mt")}
                info[corp]["checked"] = now_kst().isoformat(timespec="minutes")
            try:
                prof = build_profile(dart, corp, old, today)
            except DartError as e:
                log.warning("프로필 실패 %s: %s", corp, e)
                return False
            dump_json(f"co/{corp}.json", prof)
            return True

        done = 0
        try:
            for ok in parallel(todo, profile_job):
                done += bool(ok)
        finally:
            diag["profiles_done"] = done
            diag["profiles_left"] = len(todo) - done
            diag["profiles_sec"] = round(time.time() - t0)

        # 7) 상장사 기업개황 (사모채 발행사 연결용 법인등록번호) — 남은 예산으로 조금씩
        for code, corp in sorted(listed_cc.items()):
            if corp in info and not _stale(info[corp].get("checked"), 180):
                continue
            c = dart.company(corp)
            info[corp] = {k: c.get(k) for k in ("corp_name", "stock_name", "stock_code", "ceo_nm", "corp_cls",
                                                 "jurir_no", "adres", "hm_url", "induty_code", "est_dt", "acc_mt")}
            info[corp]["checked"] = now_kst().isoformat(timespec="minutes")

    except DartBudgetExceeded:
        diag["budget_exhausted"] = True
        log.info("호출 예산 소진 — 다음 실행에서 이어감")
    except DartQuotaExceeded as e:
        diag["quota_exceeded"] = redact(e)[:200]
    except Exception:  # noqa: BLE001 — 예상 못한 오류도 지금까지 받은 것은 저장하고 원인을 남긴다
        import traceback
        diag["crash"] = redact(traceback.format_exc())[-1500:]
        log.exception("프로필 수집 중 오류")
    finally:
        dump_json("ref/company_info.json", info)
        diag["dart_calls"] = dart.calls

def mezz_step(dart, store, today, diag):
    # 5-2) 메자닌(CB·BW·EB) 원문: 투자자·콜/풋·할증률 (최근 것부터, 회당 최대 MEZZ_DOC_MAX건)
    t0 = time.time()
    mezz_docs = load_json("ref/mezz_docs.json", {})
    since_m = (today - timedelta(days=config.MEZZ_DOC_DAYS)).isoformat()
    mtodo = sorted({r["rcept_no"] for r in store.records.values()
                    if r.get("type") in ("CB", "BW", "EB") and r.get("rcept_no") and (r.get("rcept_dt") or "") >= since_m},
                   reverse=True)
    mtodo = [x for x in mtodo if (mezz_docs.get(x) or {}).get("v") != docparse.MEZZ_DOC_VERSION][:config.MEZZ_DOC_MAX]

    def mezz_job(rno):
        try:
            docs = dart.document(rno)
        except DartError as e:
            return rno, {"error": redact(e)[:100], "v": docparse.MEZZ_DOC_VERSION}, None
        main = max(docs.values(), key=len) if docs else ""
        got = docparse.mezz_doc(main)
        miss = None
        if not got["investors"] or got["call_pct"] is None or got["premium"] is None:
            t = docparse.text_of(main)
            miss = {"rcept": rno, "got": {k: got[k] for k in ("call_pct", "call_m", "put_m", "premium")},
                    "n_inv": len(got["investors"])}
            for key, w in (("대상자", 500), ("매도청구권", 700), ("할증", 200), ("기준주가", 200)):
                i = t.find(key)
                miss[key] = t[max(0, i - 60): i + w] if i >= 0 else ""
        return rno, got, miss

    try:
        for rno, got, miss in parallel(mtodo, mezz_job):
            mezz_docs[rno] = got
            if miss and len(diag.setdefault("mezz_miss", [])) < 8:
                diag["mezz_miss"].append(miss)
    finally:
        dump_json("ref/mezz_docs.json", mezz_docs, indent=None)
        vals = [v for v in mezz_docs.values() if "error" not in v]
        diag["mezz_docs"] = {"todo": len(mtodo), "total": len(mezz_docs), "with_inv": sum(1 for v in vals if v["investors"]),
                             "with_call": sum(1 for v in vals if v["call_pct"] is not None),
                             "with_prem": sum(1 for v in vals if v["premium"] is not None), "sec": round(time.time() - t0)}


def link_bond_filings(dart, store, today, days=None):
    """공모채 레코드(회차별, 최신 공시만 남음)에 최초공시·정정·발행조건확정 이력을 붙인다."""
    from .run import ymd
    days = days or config.BOND_DOC_DAYS
    start, end = today - timedelta(days=days), today
    fl, cur = [], start
    while cur <= end:
        ce = min(cur + timedelta(days=60), end)
        for _ in range(3):
            try:
                fl += dart.list_filings(ymd(cur), ymd(ce), "C", "C002")
                break
            except DartError:
                time.sleep(20)
        cur = ce + timedelta(days=1)
    by_corp = {}
    for f in fl:
        nm = (f.get("report_nm") or "").replace(" ", "")
        if any(k.replace(" ", "") in nm for k in config.BOND_REPORT_KEYWORDS):
            by_corp.setdefault(f.get("corp_code"), []).append((f["rcept_no"], f.get("report_nm") or ""))
    recs = {}
    since = start.isoformat()
    for r in store.records.values():
        if r.get("type") == "BOND" and r.get("offering") == "공모" and r.get("rcept_no") and (r.get("rcept_dt") or "") >= since:
            recs.setdefault(r["corp_code"], []).append(r)
    n = 0
    for cc, rs in recs.items():
        # 최초 신고서(정정·발행조건확정이 아닌 것)마다 한 묶음 — 뒤따르는 정정·확정은 직전 최초 신고서에 붙인다
        fl_c = sorted(set(map(tuple, by_corp.get(cc, []))))
        origs = [x[0] for x in fl_c if "정정" not in x[1] and "발행조건" not in x[1]]
        groups = {o: [] for o in origs}
        for rno, nm in fl_c:
            o = max((x for x in origs if x <= rno), default=None)
            if o:
                groups[o].append([rno, nm])
        for r in rs:
            o = max((x for x in origs if x <= r["rcept_no"]), default=None)
            g = groups.get(o) or []
            if not g:
                continue
            orig = next((x[0] for x in g if "정정" not in x[1] and "발행조건" not in x[1]), g[0][0])
            if r.get("filings") != g or r.get("original_rcept") != orig:
                r["filings"], r["original_rcept"] = g, orig
                store.changed = True
                n += 1
    return n


def bond_doc_step(dart, store, today, diag):
    """공모채 원문: 수요예측일·신용등급 + 회차별 희망금리 밴드·확정금리 (최신 공시와 최초공시)."""
    t0 = time.time()
    bond_docs = load_json("ref/bond_docs.json", {})
    since_doc = (today - timedelta(days=config.BOND_DOC_DAYS)).isoformat()
    series_of = {}
    for r in store.records.values():
        if r.get("type") == "BOND" and r.get("offering") == "공모" and r.get("rcept_no") and (r.get("rcept_dt") or "") >= since_doc:
            sr = r.get("series_raw") or r.get("series") or ""
            for rno in {r["rcept_no"], r.get("original_rcept") or r["rcept_no"]}:
                series_of.setdefault(rno, set()).add(sr)
    originals = {r.get("original_rcept") or r.get("rcept_no") for r in store.records.values() if r.get("type") == "BOND"}
    todo = sorted(series_of, reverse=True)
    todo = [rno for rno in todo if (bond_docs.get(rno) or {}).get("v") != docparse.BOND_DOC_VERSION]

    def bond_job(rno):
        try:
            docs = dart.document(rno)
        except DartError as e:
            return rno, {"demand_dt": None, "error": redact(e)[:100], "v": docparse.BOND_DOC_VERSION}, None
        main = max(docs.values(), key=len) if docs else ""
        got = docparse.bond_schedule(main)
        got["series"] = docparse.bond_rates(main, sorted(series_of[rno]))
        miss = None
        if not all(v.get("band") for v in got["series"].values()) or (rno not in originals and not any(v.get("rate") for v in got["series"].values())):
            t = docparse.text_of(main)
            i, j = t.find("공모희망금리"), t.find("이자율")
            k = t.find("확정")
            miss = {"rcept": rno, "band": t[max(0, i - 80): i + 300] if i >= 0 else "",
                    "rate": t[max(0, j - 60): j + 200] if j >= 0 else "", "fixed": t[max(0, k - 60): k + 300] if k >= 0 else "",
                    "orig": rno in originals}
        return rno, got, miss

    try:
        for rno, got, miss in parallel(todo, bond_job):
            bond_docs[rno] = got
            if miss and len(diag.setdefault("bond_rate_miss", [])) < 8:
                diag["bond_rate_miss"].append(miss)
    finally:
        dump_json("ref/bond_docs.json", bond_docs)
        vals = [v for v in bond_docs.values() if "error" not in v]
        diag["bond_docs"] = {"todo": len(todo), "found_demand": sum(1 for v in vals if v.get("demand_dt")),
                             "found_rating": sum(1 for v in vals if v.get("rating")),
                             "with_band": sum(1 for v in vals if any(x.get("band") for x in (v.get("series") or {}).values())),
                             "with_rate": sum(1 for v in vals if any(x.get("rate") for x in (v.get("series") or {}).values())),
                             "sec": round(time.time() - t0)}


def fs_refresh(dart, corp_codes, diag):
    """지정한 회사들의 재무제표(연간·최근 분기)만 다시 받아 co/{corp}.json의 fs_annual·fs_interim을 갱신."""
    def job(cc):
        prof = load_json(f"co/{cc}.json", None)
        if not prof or not (prof.get("fs_annual") or {}).get("period"):
            return cc, None
        ay = int(prof["fs_annual"]["period"][:4])
        rows, fs = dart.full_statements(cc, ay, "11011")
        if rows:
            prof["fs_annual"] = {"period": f"{ay} 연간", "fs": fs, **fs_detail(rows)}
        fi = prof.get("fs_interim") or {}
        if fi.get("period"):
            y = int(fi["period"][:4])
            code = next((c for c, nm in config.REPORT_CODES.items() if fi["period"].endswith(nm)), None)
            if code:
                rows2, fs2 = dart.full_statements(cc, y, code)
                if rows2:
                    prof["fs_interim"] = {"period": fi["period"], "fs": fs2, **fs_detail(rows2)}
        fa = prof["fs_annual"]
        if not (fa.get("dep") or fa.get("amort")) and prof.get("annual_rcept"):
            try:
                docs = dart.document(prof["annual_rcept"])
                fill_dep_from_notes(fa, max(docs.values(), key=len) if docs else "")
            except DartError:
                pass
        dump_json(f"co/{cc}.json", prof)
        miss = None
        if rows and not (prof["fs_annual"].get("dep") or prof["fs_annual"].get("amort")):
            miss = [r.get("account_nm") for r in rows if r.get("sj_div") == "CF"][:40]
        return cc, miss

    done = with_dep = 0
    for cc, miss in parallel(corp_codes, job):
        if miss is None and cc is None:
            continue
        done += 1
        p = load_json(f"co/{cc}.json", {}) or {}
        if (p.get("fs_annual") or {}).get("dep") or (p.get("fs_annual") or {}).get("amort"):
            with_dep += 1
        elif miss and len(diag.setdefault("dep_miss", [])) < 6:
            diag["dep_miss"].append({"corp": cc, "cf": miss})
    diag["fs_refresh"] = {"targets": len(corp_codes), "done": done, "with_dep": with_dep}


def rights_step(dart, store, today, diag, max_docs=400):
    """유상증자 원문: 발행가·할인율·일정 (최근 것부터)."""
    t0 = time.time()
    docs_ = load_json("ref/rights_docs.json", {})
    since = (today - timedelta(days=config.MEZZ_DOC_DAYS)).isoformat()
    todo = sorted({r["rcept_no"] for r in store.records.values()
                   if r.get("type") == "RIGHTS" and r.get("rcept_no") and (r.get("rcept_dt") or "") >= since}, reverse=True)
    todo = [x for x in todo if (docs_.get(x) or {}).get("v") != docparse.RIGHTS_DOC_VERSION][:max_docs]

    def job(rno):
        try:
            d = dart.document(rno)
        except DartError as e:
            return rno, {"error": redact(e)[:100], "v": docparse.RIGHTS_DOC_VERSION}, None
        main = max(d.values(), key=len) if d else ""
        got = docparse.rights_doc(main)
        miss = None
        if got["issue_px"] is None or got["discount"] is None or got["pay_dt"] is None:
            t = docparse.text_of(main)
            miss = {"rcept": rno, "got": {k: got.get(k) for k in ("issue_px", "discount", "pay_dt", "record_dt", "sub_from")}}
            for key, w in (("발행가", 300), ("할인", 250), ("납입", 150), ("청약", 250)):
                i = t.find(key)
                miss[key] = t[max(0, i - 40): i + w] if i >= 0 else ""
        return rno, got, miss

    try:
        for rno, got, miss in parallel(todo, job):
            docs_[rno] = got
            if miss and len(diag.setdefault("rights_miss", [])) < 8:
                diag["rights_miss"].append(miss)
    finally:
        dump_json("ref/rights_docs.json", docs_, indent=None)
        vals = [v for v in docs_.values() if "error" not in v]
        diag["rights_docs"] = {"todo": len(todo), "total": len(docs_), **{k: sum(1 for v in vals if v.get(k)) for k in
                               ("issue_px", "discount", "pay_dt", "record_dt", "sub_from", "list_dt")}, "sec": round(time.time() - t0)}
