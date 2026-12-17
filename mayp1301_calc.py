# -*- coding: utf-8 -*-
"""Equivalent Static Force calculation per มยผ.1301/1302-61 บทที่ 1 และ บทที่ 3.

Pure math only (no Robot/COM dependency) so it can be unit-tested standalone.
"""
import bisect
from mayp1301_data import (
    FA_TABLE_SS, FA_TABLE, FV_TABLE_S1, FV_TABLE, IMPORTANCE_FACTOR,
    BANGKOK_BASIN_PERIODS, BANGKOK_BASIN_SA_5PCT,
)


def _interp_table(x, anchors, values):
    """Piecewise-linear interpolation; clamps outside the table range
    (matches how ตาราง 1.4-2/1.4-3 are meant to be read — use nearest
    anchor value beyond the tabulated range)."""
    if x <= anchors[0]:
        return values[0]
    if x >= anchors[-1]:
        return values[-1]
    i = bisect.bisect_right(anchors, x) - 1
    x0, x1 = anchors[i], anchors[i + 1]
    y0, y1 = values[i], values[i + 1]
    return y0 + (y1 - y0) * (x - x0) / (x1 - x0)


def site_coefficients(ss, s1, site_class):
    """หัวข้อ 1.4.3 -> Fa, Fv"""
    if site_class == "F":
        raise ValueError("ชั้นดินประเภท F ต้องวิเคราะห์การตอบสนองของชั้นดินเป็นกรณีไป (หัวข้อ 1.4.2)")
    fa = _interp_table(ss, FA_TABLE_SS, FA_TABLE[site_class])
    fv = _interp_table(s1, FV_TABLE_S1, FV_TABLE[site_class])
    return fa, fv


def design_spectral_params(ss, s1, site_class):
    """หัวข้อ 1.4.3-1.4.4 -> SMS, SM1, SDS, SD1"""
    fa, fv = site_coefficients(ss, s1, site_class)
    sms = fa * ss
    sm1 = fv * s1
    sds = (2.0 / 3.0) * sms
    sd1 = (2.0 / 3.0) * sm1
    return {"Fa": fa, "Fv": fv, "SMS": sms, "SM1": sm1, "SDS": sds, "SD1": sd1}


def design_spectrum_sa(t, sds, sd1):
    """Sa(T) หัวข้อ 1.4.5.1 - รูปสเปกตรัมมาตรฐาน (damping 5%, รูปแบบเดียวกับ
    ASCE 7-10 ที่ มยผ. อ้างอิงตรงในหัวข้อ 1.1.3.15):
        T0 = 0.2 * Ts,  Ts = SD1/SDS
        T <= T0        : Sa = SDS * (0.4 + 0.6*T/T0)
        T0 < T <= Ts    : Sa = SDS
        T  > Ts         : Sa = SD1 / T
    """
    if sds <= 0:
        return 0.0
    ts = sd1 / sds if sds > 0 else 0.0
    t0 = 0.2 * ts
    if t0 > 0 and t <= t0:
        return sds * (0.4 + 0.6 * t / t0)
    if t <= ts:
        return sds
    return sd1 / t


def design_spectrum_sa_bangkok_zone(t, zone):
    """หัวข้อ 1.4.5.2 - ตารางที่ 1.4-5 (damping 5%), interpolate ระหว่างจุดที่ตาราง
    ให้ไว้ (0.01, 0.2, 0.5, 1.0, 2.0, 3.0, 4.0, 5.0, 6.0 วินาที)"""
    if zone not in BANGKOK_BASIN_SA_5PCT:
        raise ValueError("โซนแอ่งกรุงเทพฯ ต้องเป็นเลข 1-10")
    return _interp_table(t, BANGKOK_BASIN_PERIODS, BANGKOK_BASIN_SA_5PCT[zone])


def fundamental_period_method_a(height_m, material):
    """สมการ 3.3-1 / 3.3-2 (วิธี ก โดยประมาณ)"""
    material = material.upper()
    if material in ("RC", "CONCRETE", "คสล", "ค.ส.ล."):
        return 0.02 * height_m
    if material in ("STEEL", "เหล็ก"):
        return 0.03 * height_m
    raise ValueError("material ต้องเป็น 'RC' หรือ 'STEEL'")


def seismic_response_coefficient(sa, importance_factor, r):
    """สมการ 3.2-2: Cs = Sa*I/R, ต้องไม่น้อยกว่า 0.01"""
    cs = sa * importance_factor / r
    return max(cs, 0.01)


def base_shear(cs, w_total):
    """สมการ 3.2-1: V = Cs * W"""
    return cs * w_total


def vertical_distribution_exponent(t):
    """หัวข้อ 3.4: k ตามคาบ T"""
    if t <= 0.5:
        return 1.0
    if t >= 2.5:
        return 2.0
    return 1.0 + (t - 0.5) / 2.0


def distribute_story_forces(v_base, heights, weights, t):
    """สมการ 3.4-1/3.4-2: Fx = Cvx * V, Cvx = wx*hx^k / sum(wi*hi^k)
    heights, weights: list ตามลำดับชั้น (ความสูงวัดจากฐาน, น้ำหนักประสิทธิผลของชั้น)
    คืนค่า list ของ (Cvx, Fx) เรียงลำดับเดียวกับ heights/weights
    """
    if len(heights) != len(weights):
        raise ValueError("heights และ weights ต้องมีจำนวนเท่ากัน")
    k = vertical_distribution_exponent(t)
    denom = sum(w * (h ** k) for w, h in zip(weights, heights))
    if denom <= 0:
        raise ValueError("ผลรวม w*h^k ต้องมากกว่า 0 (ตรวจสอบความสูง/น้ำหนักแต่ละชั้น)")
    results = []
    for w, h in zip(weights, heights):
        cvx = (w * (h ** k)) / denom
        results.append((cvx, cvx * v_base))
    return results


def importance_factor(occupancy_category):
    return IMPORTANCE_FACTOR[occupancy_category]
