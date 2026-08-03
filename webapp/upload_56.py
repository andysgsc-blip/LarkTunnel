# -*- coding: utf-8 -*-
"""
upload_56.py — plan & commit appointment records into the 5.6 预约表.

Every write is guarded:
  * 目的地  must be an existing 5.6 单选 option (UPS / AST / 私人地址 → blocked,
    never auto-create a junk option).
  * 预约账号 = the chosen 仓库供应商, mapped where needed (VAST → 元浩) and
    validated against the live 5.6 options.
  * ISA (预约号) must be numeric; written as a Number.
  * 复制时间列 stored as text 'YYYY/MM/DD HH:MM' to match existing rows.
  * Dedup by ISA — both against what already exists in 5.6 AND within the same
    batch (a grouped 预约号 covering several containers is ONE appointment).

Delivery-plan interlink (出库计划互联)
  * Every warehouse supplier has its own 5.x delivery-plan table (see
    PLAN_TABLES). For each NEW appointment created in 5.6, ONE new trip
    record is created in that supplier's 5.x table, linked via the 5.x
    two-way link field 预约信息 → the 5.6 back-link (5.2 出库计划 卡尔加里
    etc.) fills in automatically, and the 5.x ISA/预约时间 formula columns
    resolve from the link.
  * An appointment that already exists in 5.6 but has NO trip yet (and whose
    预约账号 matches the chosen supplier) gets the missing trip backfilled.

3.1 实际板数 reconciliation (板数校验 + 回写)
  * Each uploaded row is matched to its 3.1 inventory row by
    柜号+路线+仓库供应商; the file's pallet count is written into the TEXT
    column 实际板数. Rows resolving to the SAME 3.1 record form a group:
    split appointments (PART1/PART2 — different ISA, same 柜号+路线) SUM,
    same-ISA duplicates count once, and a same-ISA mismatch refuses the
    whole group as 'conflict'. Statuses: fill (empty), update (existing is
    a plain differing number), same, keep (non-numeric human text — NEVER
    overwritten), conflict, dup (sibling of the group's writer row).
  * GUARD: if |group total − 预计板数| > PALLET_DIFF_BLOCK the group is
    BLOCKED and poisons every involved ISA — a grouped 预约号 covering
    several containers must not be created via a sibling row. Blocked rows
    write nothing: no 5.6 create, no trip, no pallet write.

Ownership guard (合并版出库计划)
  * The consolidated smartsheet mixes every warehouse's CONTAINERS in one
    sheet, and a container's routes span regions (a BESTAR container serves
    YEG/YVR too — route prefixes must NOT gate anything). The guard is 3.1
    ownership instead: a row whose 柜号+路线 exists in 3.1 only under a
    DIFFERENT 仓库供应商 is blocked, so its appointment can never be created
    under the wrong 预约账号.

`plan()` performs only READS. `commit()` is the sole writer (create records).
"""

import re
import json
import math
import uuid
import threading
import lark_client as lark

# 仓库供应商 → 5.6 预约账号 alias (from config warehouses[].accountAlias /
# warehouses[].account: VAST books as 元浩; CAL-5505 books as BESTAR).
ACCOUNT_ALIAS = {"VAST": "元浩", "CAL-5505": "BESTAR"}

# Serialize commit() across HTTP threads (server is ThreadingHTTPServer):
# dedup is check-then-write against /records/search, so two concurrent
# commits for the same ISA would both pass the check and double-create.
_write_lock = threading.Lock()

# 仓库供应商 → 对应的 5.x 出库计划表（每个供应商一张表）。CAL-5505 走 BESTAR。
PLAN_TABLES = {
    "BESTAR": "5.2 BESTAR-CAL",
    "CAL-5505": "5.2 BESTAR-CAL",
    "WBLL": "5.3 WBLL-EDM",
    "VAST": "5.4 VAST-VAN-01",
    "GFL": "5.5 GFL-VAN-02",
}

# 每张 5.x 表上指向 5.6 的双向关联字段（单值）。写这一个字段即可互联。
TRIP_LINK_FIELD = "预约信息"

# 5.6 上对应各 5.x 表的回链字段（对线上 schema 核实于 2026-07-29），
# 用于判断“已存在的预约是否已关联出库计划”。
LINK_ON_56 = {
    "5.2 BESTAR-CAL": "5.2 出库计划 卡尔加里",
    "5.3 WBLL-EDM": "5.3 出库计划 埃德蒙顿",
    "5.4 VAST-VAN-01": "5.4 出库计划 温哥华",
    "5.5 GFL-VAN-02": "5.5 出库计划-GFL-预约信息",
}

# ---- 3.1 实际板数 reconciliation -------------------------------------------
# 上传时把文件里的板数写进 3.1 的实际板数（文本字段，核实于 2026-07-30）。
# 匹配键 = 柜号/AWB + 目的地路线 + 仓库供应商（同一柜号按路线拆多行）；
# 柜号精确匹配不到时回退为前缀匹配（拆柜后缀 …A/…B）。
F31 = {"awb": "柜号/AWB", "warehouse": "仓库供应商", "route": "目的地路线",
       "actual": "实际板数", "estimated": "预计板数"}

# 文件板数与 3.1 预计板数（公式列）差距超过该值 → 拦截该行上传并报错。
PALLET_DIFF_BLOCK = 3

# NOTE: 3.1's 仓库供应商 is the container's OPERATING warehouse and its routes
# span regions (a BESTAR container serves YEG/YVR too — confirmed live
# 2026-08-01), so route prefixes must never gate uploads. Ownership is the
# guard; warehouses booking under the same 5.x plan table (CAL-5505≈BESTAR,
# per PLAN_TABLES) are one owner.
def _same_owner(a, b):
    a, b = (a or "").strip(), (b or "").strip()
    if not a or not b:
        return True   # blank 3.1 仓库供应商 cannot prove foreign ownership
    return PLAN_TABLES.get(a, a) == PLAN_TABLES.get(b, b)


def fmt_time(appt):
    """Normalise a parsed appointment to '2026/07/24 09:00' (5.6 stored format)."""
    if not appt:
        return None
    s = str(appt)
    m = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})[ T](\d{1,2}):(\d{2})", s)
    if m:
        y, mo, d, h, mi = m.groups()
        return f"{y}/{int(mo):02d}/{int(d):02d} {int(h):02d}:{mi}"
    return None


def map_account(warehouse, valid_accounts):
    """(account, reason) — the 预约账号 to write, or a block reason."""
    w = (warehouse or "").strip()
    if not w:
        return None, "未选择仓库供应商（预约账号）"
    if w in valid_accounts:
        return w, None
    alias = ACCOUNT_ALIAS.get(w)
    if alias and alias in valid_accounts:
        return alias, None
    return None, f"「{w}」不是 5.6 合法预约账号"


def _t56():
    return lark.config_values()["tables"]["5.6"]


def _base():
    return lark.config_values()["base_token"]


def _existing_isas(isas, extra_fields=()):
    """Map isa -> list of existing 5.6 rows (dedup key). READ."""
    base, t56 = _base(), _t56()
    fields = ["ISA", "目的地", "预约账号", *extra_fields]
    out = {}
    for isa in isas:
        hits = lark._api(
            "POST", f"/open-apis/bitable/v1/apps/{base}/tables/{t56}/records/search",
            payload={"filter": {"conjunction": "and", "conditions": [
                {"field_name": "ISA", "operator": "is", "value": [str(isa)]}]},
                "field_names": fields, "automatic_fields": False},
            query={"page_size": 50},
        ).get("items", [])
        out[isa] = hits
    return out


def _link_ids(v):
    """record_ids inside a link-field value as returned by the read APIs."""
    if isinstance(v, dict):
        return list(v.get("link_record_ids") or v.get("record_ids") or [])
    if isinstance(v, list):
        out = []
        for x in v:
            if isinstance(x, dict):
                out.extend(x.get("link_record_ids") or x.get("record_ids") or [])
            elif isinstance(x, str):
                out.append(x)
        return out
    return []


def _t31():
    return lark.config_values()["tables"]["3.1"]


def _flat_text(v):
    """Text out of a search-API field value (segments list / wrapped / plain)."""
    if isinstance(v, list):
        return "".join(x.get("text", "") for x in v if isinstance(x, dict)).strip()
    if isinstance(v, dict):
        return _flat_text(v.get("value")) if "value" in v else ""
    if v is None:
        return ""
    return str(v).strip()


def _num_of(v):
    """Number out of a search-API field value ({'type':2,'value':[n]} / text
    segments / plain). None when not numeric."""
    if isinstance(v, dict) and "value" in v:
        v = v["value"]
    if isinstance(v, list):
        if v and isinstance(v[0], dict):   # text-segment list -> flatten first
            v = _flat_text(v)
        else:
            v = v[0] if v else None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _fmt_n(x):
    return str(int(x)) if float(x).is_integer() else ("%g" % x)


def _search_31(awb_op, awb, route):
    """One Feishu search: 3.1 rows for 柜号(op)+路线, ALL warehouses. READ."""
    base, t31 = _base(), _t31()
    return lark._api(
        "POST", f"/open-apis/bitable/v1/apps/{base}/tables/{t31}/records/search",
        payload={"filter": {"conjunction": "and", "conditions": [
            {"field_name": F31["awb"], "operator": awb_op, "value": [awb]},
            {"field_name": F31["route"], "operator": "is", "value": [route]}]},
            "field_names": [F31["awb"], F31["warehouse"],
                            F31["actual"], F31["estimated"]],
            "automatic_fields": False},
        query={"page_size": 20},
    ).get("items", [])


def _resolve_31(awb, route, warehouse):
    """-> (rows, wrong_whs): the selected warehouse's own 3.1 rows for
    柜号+路线, or the foreign warehouses that own them. Searches are unscoped
    and partitioned client-side (the response carries 仓库供应商), so the
    whole resolution costs 1 request, or 2 when the 拆柜-suffix fallback runs.
    READ."""
    def _wh(h):
        return _flat_text((h.get("fields") or {}).get(F31["warehouse"]))

    def _mine(rows):
        return [h for h in rows if _same_owner(_wh(h), warehouse)]

    hits = _search_31("is", awb, route)
    own = _mine(hits)
    if own:
        return own, None
    # my row may be a 拆柜/截断 variant (exactly ONE extra trailing char,
    # …A/…B or the restored 8th digit) even when the exact 柜号 exists under
    # another warehouse. The tight fullmatch also keeps combined cells like
    # 「MATU…/ZCSU…」 from masquerading as this container's row.
    pat = re.compile(re.escape(awb) + r"[A-Z0-9]")
    extra = [h for h in _search_31("contains", awb, route)
             if pat.fullmatch(_flat_text((h.get("fields") or {}).get(F31["awb"])))]
    own = _mine(extra)
    if own:
        return own, None
    seen = {h.get("record_id") for h in hits}
    foreign = hits + [h for h in extra if h.get("record_id") not in seen]
    if foreign:
        return [], sorted({_wh(h) or "?" for h in foreign})
    return [], None


def _pallet_probe(rec, warehouse, cache):
    """Per-row 3.1 match for the pallet reconciliation AND the ownership
    guard. Terminal pallet statuses (nofile / nomatch / ambiguous) are decided
    here; matched rows carry raw numbers and are judged per 3.1-record GROUP
    in _pallet_groups(). When the 柜号+路线 exists in 3.1 only under a
    DIFFERENT 仓库供应商, `wrong_warehouse` is set — plan() blocks the row so
    an appointment can never be created under the wrong account."""
    awb = str(rec.get("awb") or "").strip()
    route = str(rec.get("route") or "").strip()
    out = {"status": None, "note": None}

    raw = rec.get("pallets")
    pnum = None
    if raw is None or str(raw).strip() == "":
        out.update(status="nofile", note="文件无板数")
    else:
        try:
            pnum = float(raw)
        except (TypeError, ValueError):
            out.update(status="nofile", note=f"板数「{raw}」非数字")
        else:
            if not math.isfinite(pnum):   # NaN/inf would slip past the guard
                out.update(status="nofile", note=f"板数「{raw}」不是有效数字")
                pnum = None
    if pnum is not None:
        out["value"] = _fmt_n(pnum)
        out["pnum"] = pnum

    if not awb or not route:
        if out["status"] is None:
            out.update(status="nomatch", note="缺柜号/路线，无法匹配 3.1")
        return out

    key = (awb, route)
    if key not in cache:   # warehouse is constant per plan(), so the resolved
        cache[key] = _resolve_31(awb, route, warehouse)   # verdict is cacheable
    rows, wrong = cache[key]

    if wrong:
        out["wrong_warehouse"] = wrong
        if out["status"] is None:
            out["status"] = "nomatch"
        out["note"] = f"3.1 中该柜号+路线属于仓库「{'/'.join(wrong)}」，非所选仓库"
        return out
    if not rows:
        if out["status"] is None:
            out.update(status="nomatch", note="3.1 无匹配行")
        return out
    if len(rows) > 1:
        if out["status"] is None:
            out.update(status="ambiguous", note=f"3.1 匹配 {len(rows)} 行，请手动处理")
        return out

    f = rows[0].get("fields") or {}
    out.update(record_id=rows[0]["record_id"],
               estimated=_num_of(f.get(F31["estimated"])),
               existing=_flat_text(f.get(F31["actual"])) or None)
    return out


def _pallet_groups(records, plans):
    """Judge matched rows per 3.1 record. Split appointments (PART1/PART2 —
    same 柜号+路线, different ISA) are SUMMED: the group total is what 实际板数
    means and what the diff guard compares against 预计板数; judging per row
    would spuriously block every split. Same-ISA duplicate rows count once;
    a same-ISA pallet mismatch poisons the group as 'conflict' (no write).
    The group's first row carries the write; siblings become 'dup'.
    Returns blocked_isas: {isa: awb} for every ISA in a diff-blocked group."""
    blocked_isas = {}
    groups = {}
    for rec, p in zip(records, plans):
        if p and p.get("record_id") and "pnum" in p:
            isa = str(rec.get("isa") or "").strip()
            groups.setdefault(p["record_id"], []).append((isa, p, rec))

    for rows in groups.values():
        by_isa, conflict = {}, False
        for isa, p, _r in rows:
            vals = by_isa.setdefault(isa, set())
            vals.add(p["pnum"])
            if len(vals) > 1:
                conflict = True
        if conflict:
            pairs = sorted(f"ISA{isa}:{'/'.join(_fmt_n(v) for v in sorted(vs))}"
                           for isa, vs in by_isa.items() if len(vs) > 1)
            for _isa, p, _r in rows:
                p.update(status="conflict",
                         note=(f"同一 3.1 行板数不一致（{'; '.join(pairs)}），"
                               f"均未写入，请人工处理"))
            continue

        total = sum(next(iter(vs)) for vs in by_isa.values())
        value = _fmt_n(total)
        multi = len(by_isa) > 1
        breakdown = "+".join(_fmt_n(next(iter(vs))) for vs in by_isa.values())
        first_p = rows[0][1]
        est = first_p.get("estimated")

        if est is not None and abs(total - est) > PALLET_DIFF_BLOCK:
            note = (f"板数差异过大：文件{'合计 ' if multi else ' '}{value}"
                    + (f"（{breakdown}）" if multi else "")
                    + f" vs 预计板数 {_fmt_n(est)}（差 {_fmt_n(abs(total - est))}"
                      f" > {PALLET_DIFF_BLOCK}），已阻止上传")
            for isa, p, r in rows:
                p.update(status="blocked", note=note, value=value)
                if isa and isa not in blocked_isas:
                    blocked_isas[isa] = str(r.get("awb") or "?")
            continue

        existing = first_p.get("existing")
        extra = f"多预约合计 {breakdown} = {value}" if multi else None
        if not existing:
            status, note = "fill", extra
        else:
            old = _num_of(existing)
            if old is not None and old == total:
                status, note = "same", "与现值一致"
            elif re.fullmatch(r"\d+(?:\.\d+)?", existing):
                status = "update"
                note = f"原值 {existing} → {value}" + (f"（{extra}）" if extra else "")
            else:
                # non-numeric human annotation (e.g. "13P-9") — never clobber
                status = "keep"
                note = f"已有人工值「{existing}」，未覆盖（文件板数 {value}）"
        if est is None and status in ("fill", "update"):
            note = ((note or "") + "（预计板数为空，未校验差异）").strip()
        first_p.update(status=status, note=note, value=value)
        for _isa, p, _r in rows[1:]:
            p.update(status="dup", value=value,
                     note="并入同行合计" + (f"（{extra}）" if extra else ""))
    return blocked_isas


def plan(records, warehouse):
    """READ-ONLY. Decide, for each record, what would happen in 5.6 AND in the
    supplier's 5.x delivery-plan table.
    Returns {'items': [...], 'summary': {...}, 'account': str|None,
             'plan_table': str|None}."""
    t56 = _t56()
    fm = lark.field_meta(t56)["by_name"]
    valid_dests = set((fm.get("目的地") or {}).get("options", {}).values())
    valid_accounts = set((fm.get("预约账号") or {}).get("options", {}).values())
    account, acc_reason = map_account(warehouse, valid_accounts)

    plan_table = PLAN_TABLES.get((warehouse or "").strip())
    link56 = LINK_ON_56.get(plan_table)

    isas = {str(r.get("isa")).strip() for r in records
            if str(r.get("isa") or "").strip().isdigit()}
    existing = _existing_isas(isas, extra_fields=(link56,) if link56 else ())

    wh_raw = (warehouse or "").strip()
    planned = set()       # ISAs already scheduled to be created in THIS batch
    trip_planned = set()  # ISAs whose trip (new or backfill) is already planned
    p_cache = {}          # (awb, route) -> 3.1 rows, shared across the batch

    # Pass 1 — pallet reconciliation (READ). Per-row 3.1 matching, then a
    # per-3.1-record GROUP judgement (PART split appointments sum; the diff
    # guard compares the group total). Skipped when the account is invalid:
    # every row blocks on the account anyway. A diff-blocked group poisons
    # every involved ISA — a grouped 预约号 covers several containers and
    # must not be created via a sibling row behind the block.
    pallet_plans = []
    foreign_isas = {}  # isa -> (awb, warehouses) of a wrong-warehouse row
    for r in records:
        isa = str(r.get("isa") or "").strip()
        # probe only rows that can act: valid ISA + account, and a route that
        # passes the 5.6 gate (an off-options route blocks regardless, so its
        # probe would spend API requests to learn nothing actionable)
        p = (_pallet_probe(r, wh_raw, p_cache)
             if isa.isdigit() and not acc_reason
             and str(r.get("route") or "").strip() in valid_dests else None)
        pallet_plans.append(p)
        # a foreign container poisons its whole ISA group, exactly like the
        # diff guard: the appointment must not be created via a sibling row
        if p and p.get("wrong_warehouse") and isa not in foreign_isas:
            foreign_isas[isa] = (str(r.get("awb") or "?"), p["wrong_warehouse"])
    blocked_isas = _pallet_groups(records, pallet_plans)

    items = []
    for r, pallet in zip(records, pallet_plans):
        awb = r.get("awb")
        route = r.get("route")
        isa = str(r.get("isa") or "").strip()
        t = fmt_time(r.get("appointment"))
        it = {"awb": awb, "route": route, "isa": isa or None,
              "account": account, "time": t, "action": None, "reason": None,
              "exists": False, "trip": {"do": "none"}}

        ex = existing.get(isa) or []
        if pallet is not None:
            it["pallet"] = pallet
        if not isa.isdigit():
            it["action"], it["reason"] = "block", "无有效预约号(ISA)"
        elif isa in blocked_isas or isa in foreign_isas:
            # poisoned ISA group — one row tripped the diff guard or belongs
            # to another warehouse. Decided BEFORE the exists/skip branches:
            # the shared appointment must not be created, nor trips backfilled
            # or pallets written, via ANY row of the group.
            p = pallet or {}
            if p.get("status") == "blocked" or p.get("wrong_warehouse"):
                reason = p.get("note") or "已拦截"          # this row tripped it
            elif isa in blocked_isas:
                reason = (f"同预约号(ISA)下柜号 {blocked_isas[isa]} 板数差异"
                          f"超限，整组已阻止上传")
            else:
                f_awb, whs = foreign_isas[isa]
                reason = f"同预约号(ISA)下柜号 {f_awb} 属于仓库「{'/'.join(whs)}」"
            if isa in foreign_isas:
                reason += "，已拦截（请核对仓库供应商后再上传）"
            if ex:
                it["exists"] = True
                reason += "（该预约已存在，本次不补建出库计划、不更新板数）"
            it["action"], it["reason"] = "block", reason
        elif ex:
            it["action"], it["reason"], it["exists"] = "skip", "当前派送记录已存在", True
            dests = sorted({lark.display_value("目的地", h["fields"].get("目的地"), None)
                            for h in ex if h.get("fields", {}).get("目的地")})
            if dests:
                it["existing_dest"] = ", ".join(dests)
            it["trip"] = _trip_for_existing(ex, isa, account, plan_table,
                                            link56, trip_planned)
        elif isa in planned:
            it["action"], it["reason"], it["exists"] = "skip", "当前派送记录已存在", True
            it["trip"] = {"do": "none", "note": "同批已处理"}
        elif route not in valid_dests:
            it["action"], it["reason"] = "block", f"路线「{route}」非 5.6 目的地选项"
        elif acc_reason:
            it["action"], it["reason"] = "block", acc_reason
        else:
            it["action"] = "create"
            fields = {"ISA": int(isa), "目的地": route, "预约账号": account}
            if t is not None:   # date-only 派送时间 has no HH:MM — omit, the
                fields["复制时间列"] = t   # API rejects null field values
            it["fields"] = fields
            planned.add(isa)
            if plan_table:
                it["trip"] = {"do": "create", "table": plan_table}
                trip_planned.add(isa)
            else:
                it["trip"] = {"do": "none", "note": "该供应商无对应出库计划表"}
        items.append(it)

    summary = {"create": 0, "skip": 0, "block": 0, "exists": 0,
               "trip_create": 0, "trip_backfill": 0,
               "pallet_write": 0, "pallet_block": 0}
    for it in items:
        summary[it["action"]] += 1
        if it.get("exists"):
            summary["exists"] += 1
        do = (it.get("trip") or {}).get("do")
        if do == "create":
            summary["trip_create"] += 1
        elif do == "backfill":
            summary["trip_backfill"] += 1
        p = it.get("pallet") or {}
        if p.get("status") == "blocked":
            summary["pallet_block"] += 1
        elif it["action"] != "block" and p.get("status") in ("fill", "update"):
            summary["pallet_write"] += 1
    return {"items": items, "summary": summary, "account": account,
            "account_reason": acc_reason, "plan_table": plan_table}


def _trip_for_existing(ex_rows, isa, account, plan_table, link56, trip_planned):
    """Trip decision for an ISA that already exists in 5.6:
    linked / backfill (missing trip, same account) / none."""
    if not plan_table or not link56:
        return {"do": "none"}
    for h in ex_rows:
        if _link_ids((h.get("fields") or {}).get(link56)):
            return {"do": "linked", "table": plan_table}
    if isa in trip_planned:
        return {"do": "none", "note": "同批已补建"}
    same_acc = [h for h in ex_rows
                if (h.get("fields") or {}).get("预约账号") == account]
    if account and same_acc:
        trip_planned.add(isa)
        return {"do": "backfill", "table": plan_table,
                "append_to": same_acc[0]["record_id"]}
    return {"do": "none", "note": "预约账号不同，不补建出库计划"}


def _ctoken(*parts):
    """Deterministic idempotency token: an identical retried batch reuses the
    same client_token, so an ambiguous failure (client timeout after the
    server actually wrote) cannot double-create on re-commit."""
    return str(uuid.uuid5(uuid.NAMESPACE_URL, "larktunnel|" + "|".join(parts)))


def commit(records, warehouse):
    """Re-plan (fresh existence check), CREATE the 'create' items in 5.6, then
    create the linked trip records in the supplier's 5.x delivery-plan table
    (new trips for new appointments + backfills for link-less existing ones).
    Returns the plan items, annotated with record_id / trip.record_id / errors.
    Serialized process-wide — see _write_lock."""
    with _write_lock:
        return _commit_locked(records, warehouse)


def _commit_locked(records, warehouse):
    base, t56 = _base(), _t56()
    result = plan(records, warehouse)
    creates = [it for it in result["items"] if it["action"] == "create"]

    if creates:
        records_payload = [{"fields": it["fields"]} for it in creates]
        ctoken = _ctoken("56", base, t56,
                         json.dumps(records_payload, ensure_ascii=False, sort_keys=True))
        try:
            data = lark._api(
                "POST",
                f"/open-apis/bitable/v1/apps/{base}/tables/{t56}/records/batch_create",
                payload={"records": records_payload}, query={"client_token": ctoken},
            )
            made = data.get("records", [])
            for it, rec in zip(creates, made):
                it["record_id"] = rec.get("record_id")
                it["committed"] = True
        except Exception as e:  # LarkError or transport/parse errors alike:
            for it in creates:  # never let one write phase nuke the response
                it["committed"] = False
                it["error"] = str(e)

    _commit_trips(result)
    _commit_pallets(result)
    return result


def _commit_trips(result):
    """Create the planned 5.x trip records. Writing the 5.x 预约信息 two-way
    link auto-fills the 5.6 back-link, so one create per trip is enough.
    A failed trip create leaves the 5.6 appointment intact — the next upload
    re-plans it as a 'backfill', so the link converges."""
    jobs = []  # (item, appointment_record_id)
    for it in result["items"]:
        trip = it.get("trip") or {}
        if trip.get("do") == "create" and it.get("record_id"):
            jobs.append((it, it["record_id"]))
        elif trip.get("do") == "backfill" and trip.get("append_to"):
            jobs.append((it, trip["append_to"]))
    if not jobs:
        return

    base = _base()
    tables = lark.config_values()["tables"]
    label = result.get("plan_table")
    tid = tables.get(label)
    if not tid:
        for it, _ in jobs:
            it["trip"]["committed"] = False
            it["trip"]["error"] = f"config.js 中找不到表「{label}」"
        return

    payload = [{"fields": {TRIP_LINK_FIELD: [rid]}} for _, rid in jobs]
    ctoken = _ctoken("trip", base, tid, ",".join(sorted(rid for _, rid in jobs)))
    try:
        data = lark._api(
            "POST",
            f"/open-apis/bitable/v1/apps/{base}/tables/{tid}/records/batch_create",
            payload={"records": payload}, query={"client_token": ctoken},
        )
        made = data.get("records", [])
        for (it, _), rec in zip(jobs, made):
            it["trip"]["record_id"] = rec.get("record_id")
            it["trip"]["committed"] = True
    except Exception as e:  # keep the committed 5.6 items in the response
        for it, _ in jobs:
            it["trip"]["committed"] = False
            it["trip"]["error"] = str(e)


def _commit_pallets(result):
    """batch_update 3.1 实际板数, one write per 3.1-record GROUP. A group's
    value lives on its writer row (status fill/update, set by _pallet_groups);
    the group WRITES when ANY of its rows survived planning — writer or 'dup'
    sibling with a successful/skipped action — so file row order cannot lose
    a write when only the writer's own row was blocked (e.g. its ISA poisoned
    by a different group). Never touched: fully-blocked groups, conflict/
    keep/same groups, rows whose 5.6 create failed, rows without a 3.1 match."""
    groups = {}   # record_id -> {"writer": p, "ok": bool, "rows": [p, ...]}
    for it in result["items"]:
        p = it.get("pallet") or {}
        rid = p.get("record_id")
        if not rid or p.get("status") not in ("fill", "update", "dup"):
            continue
        g = groups.setdefault(rid, {"writer": None, "ok": False, "rows": []})
        g["rows"].append(p)
        if p.get("status") in ("fill", "update"):
            g["writer"] = p
        if (it.get("action") == "skip"
                or (it.get("action") == "create" and it.get("record_id"))):
            g["ok"] = True

    jobs = [g["writer"] for g in groups.values() if g["writer"] and g["ok"]]
    if jobs:
        base, t31 = _base(), _t31()
        payload = [{"record_id": p["record_id"],
                    "fields": {F31["actual"]: p["value"]}} for p in jobs]
        ctoken = _ctoken("pallet", base, t31,
                         json.dumps({p["record_id"]: p["value"] for p in jobs},
                                    sort_keys=True))
        try:
            lark._api(
                "POST",
                f"/open-apis/bitable/v1/apps/{base}/tables/{t31}/records/batch_update",
                payload={"records": payload}, query={"client_token": ctoken},
            )
            for p in jobs:
                p["committed"] = True
        except Exception as e:
            for p in jobs:
                p["committed"] = False
                p["error"] = str(e)
    # mirror the writer's outcome onto its dup siblings
    for g in groups.values():
        w = g["writer"]
        if not w or "committed" not in w:
            continue
        for p in g["rows"]:   # every non-writer row here is a dup by construction
            if p is not w:
                p["committed"] = w["committed"]
                if w.get("error"):
                    p["error"] = w["error"]
