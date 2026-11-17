"""
DB_type 판정 (설계서 3.3).

라우팅 순서:
  1) 원본 분류값이 '고객'을 가리키면 고객티어로 즉시 확정 (customer_tier_source)
  2) 고객 계약 실적 회사 리스트와 회사명이 완전일치하면 고객티어 (customer_tier_company_list, 선택)
  3) 원본 분류값이 협력사/경쟁사/기타면 그 값을 그대로 DB_type으로 (category_routing) — 등급 체계 밖
  4) 그 외(잠재고객)는 Fit × Engagement 2x2 판정으로 잠재고객 A/B/C급
"""
from __future__ import annotations


def _signal_is_high(row: dict, signal: dict) -> bool:
    if signal.get("enabled") is False:
        return False
    field = signal.get("field")

    if "high_if" in signal:
        # 서술형 조건 — build_master.compute_derived_conditions()가 미리 계산한 _cond_<field> 값을 본다
        return bool(row.get(f"_cond_{field}", False))

    val = row.get(field)
    if val is None or (isinstance(val, str) and not val.strip()):
        return False
    text = str(val)
    if "high_if_values" in signal:
        return text in [str(v) for v in (signal.get("high_if_values") or [])]
    if "high_if_keywords" in signal:
        return any(k in text for k in (signal.get("high_if_keywords") or []))
    return False


def compute_axis(row: dict, signals: list[dict]) -> tuple[str, list[str]]:
    """OR 결합(승급형): 신호 하나라도 '고'면 축 전체 '고'. 반환: (축판정, 근거 신호 목록)"""
    evidences = [s.get("label") or s.get("field") for s in (signals or []) if _signal_is_high(row, s)]
    return ("고" if evidences else "저"), evidences


def db_type_from_axes(fit: str, engagement: str, mapping_cfg: dict) -> str:
    for m in mapping_cfg.get("mapping", []):
        if m["fit"] == fit and m["engagement"] == engagement:
            return m["db_type"]
    return mapping_cfg.get("no_signal_default", "잠재고객C급")


def _routed(db_type: str, source: str) -> dict:
    return {"fit_score": None, "engagement_score": None, "fit_evidence": "", "engagement_evidence": "",
            "db_type": db_type, "no_signal": False, "tier_source": source}


def determine_db_type(row: dict, fer_cfg: dict, mapping_cfg: dict) -> dict:
    """반환: fit_score, engagement_score, fit_evidence, engagement_evidence, db_type, no_signal, tier_source"""
    tier = mapping_cfg.get("customer_tier_source") or {}
    if tier.get("field") and str(row.get(tier["field"]) or "").strip() in (tier.get("tier_if_values") or []):
        return _routed("고객티어", f"{tier['field']}={row.get(tier['field'])}")

    company_list = mapping_cfg.get("customer_tier_company_list") or {}
    known = company_list.get("exact_match_companies") or []
    company = row.get(company_list.get("match_field", "company_name_norm"))
    if company and company in known:
        return _routed("고객티어", f"company_name_norm={company} (계약 실적 회사 리스트 완전일치)")

    routing = mapping_cfg.get("category_routing") or {}
    category = str(row.get(routing.get("field")) or "").strip()
    if category and category in (routing.get("values") or []):
        return _routed(category, f"{routing['field']}={category}")

    fit, fit_ev = compute_axis(row, fer_cfg.get("fit_signals", []))
    eng, eng_ev = compute_axis(row, fer_cfg.get("engagement_signals", []))
    return {
        "fit_score": fit, "engagement_score": eng,
        "fit_evidence": ",".join(fit_ev), "engagement_evidence": ",".join(eng_ev),
        "db_type": db_type_from_axes(fit, eng, mapping_cfg),
        "no_signal": not fit_ev and not eng_ev,
        "tier_source": None,
    }
