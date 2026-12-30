"""Uji algoritma komisi (V5.9: 2% -> 1% bila tidak muat, nonaktif hanya margin minus; mode EKSTREM, komisi minimum 2%, batas rugi (bawaan 1,5% harga, bisa diubah di sidebar)). Jalankan: python test_v53.py"""
import math, random
from engine import analyze, MODES, MIN_PCT, LOSS_TOLERANCE_PCT

def rec(price, old_pct, margin_before):
    """margin_before = margin bersih master + komisi awal."""
    fee = price * old_pct / 100
    return {'validation': 'OK', 'price': price, 'old_pct': old_pct, 'old_fee': fee, 'old_margin': margin_before - fee}

def check(r, kw):
    out = analyze(r, **kw)
    k = MODES[kw.get('mode', 'EKSTREM')]
    mp = kw.get('min_profit', 0); limit = min(kw.get('max_pct', 30), kw.get('target_pct', 30))
    assert out['status'] in ('NAIK', 'TURUNKAN', 'TETAP', 'REVIEW NONAKTIF'), out
    before = r['old_margin'] + r['old_fee']; old = r['old_pct']; price = r['price']
    tol_rp = price * kw.get('loss_tolerance_pct', LOSS_TOLERANCE_PCT) / 100
    if out['status'] == 'REVIEW NONAKTIF':
        if mp > 0 and before < mp: return out
        # V5.9: nonaktif hanya bila margin sudah minus dari awal (atau batas komisi < 1%)
        assert before < -0.01 or limit < 1, ('nonaktif padahal margin tidak minus', r, kw, out)
        return out
    p = out['proposed_pct']; cost = price * p / 100; remain = before - cost
    assert p >= 1 - 1e-9, ('ada usulan di bawah komisi minimum', r, kw, out)
    if out['status'] != 'TETAP': assert p == int(p) and p <= limit + 1e-9, (r, kw, out)
    if out.get('floor_applied'):
        assert p in (1, MIN_PCT), (r, kw, out)
        if p == MIN_PCT: assert remain + 0.01 >= (mp if mp > 0 else -tol_rp), ('rugi melebihi batas', r, kw, out)
        # komisi minimum hanya dipakai bila batas aman memang di bawah 2%
        assert math.floor(min(limit, max(before, 0) / (1 + k) * 100 / price, (before - mp) * 100 / price) + 1e-9) < MIN_PCT, (r, kw, out)
        return out
    assert remain + 0.01 >= k * cost, ('jarak aman dilanggar', r, kw, out)
    assert remain + 0.01 >= mp, ('di bawah margin minimum', r, kw, out)
    cap_i = math.floor(out['hard_cap'] + 1e-9)
    if out['status'] == 'TETAP':
        assert p == old and cap_i <= old <= out['hard_cap'] + 1e-9, (r, out)
    if out['status'] == 'TURUNKAN':
        assert old > out['hard_cap'] and p == cap_i, ('turun tidak pas ke batas', r, out)
    if out['status'] == 'NAIK':
        assert p > old and p <= cap_i, (r, out)
        if kw.get('max_increase') is None:
            assert p == cap_i, ('naik tidak pas ke batas', r, out)
    return out

def test_random(n=60000):
    random.seed(58)
    for _ in range(n):
        price = random.choice([5000, 15000, 25000, 49900, 92460, 99000, 250000, 1_200_000])
        old = random.choice([0, 1, 2, 2.5, 3, 4.7, 5, 8, 10, 12, 15, 20, 25, 30])
        kw = dict(mode=random.choice(list(MODES)), min_profit=random.choice([0, 0, 0, 1000, 5000]), loss_tolerance_pct=random.choice([0, 0.5, 1, 1.5, 2, 3]),
                  max_pct=random.choice([10, 20, 30]), target_pct=30, max_increase=random.choice([None, None, 1, 3, 5]))
        check(rec(price, old, price * random.uniform(-0.1, 0.9)), kw)

def test_examples():
    # Harga Rp100.000, margin sebelum affiliate Rp25.000.
    assert analyze(rec(100000, 5, 25000))['proposed_pct'] == 12                       # Ekstrem: 25.000/2 -> 12%
    assert analyze(rec(100000, 5, 25000), mode='AGRESIF')['proposed_pct'] == 11       # 25.000/2,25
    assert analyze(rec(100000, 5, 25000), mode='SEIMBANG')['proposed_pct'] == 10      # 25.000/2,5
    assert analyze(rec(100000, 5, 25000), mode='KONSERVATIF')['proposed_pct'] == 8    # 25.000/3
    # Tekiro Solder: harga Rp92.460, margin Rp4.351 -> 2% (masih untung)
    assert analyze(rec(92460, 0, 4351))['proposed_pct'] == 2
    # Margin Rp3.500 / harga Rp100.000: dulu 1%, sekarang komisi minimum 2% (sisa Rp1.500, masih untung)
    out = analyze(rec(100000, 1, 3500)); assert out['status'] == 'NAIK' and out['proposed_pct'] == 2 and out['floor_applied']
    # Margin Rp1.600: komisi 2% rugi Rp400 (0,4% harga) -> masih boleh
    assert analyze(rec(100000, 0, 1600))['proposed_pct'] == 2
    # Margin Rp1.400: rugi Rp600 (0,6% harga) -> masih boleh dengan batas 1,5%
    assert analyze(rec(100000, 0, 1400))['proposed_pct'] == 2                          # rugi Rp600 (0,6%) <= 1,5%
    assert analyze(rec(100000, 0, 1400), loss_tolerance_pct=0.5)['proposed_pct'] == 1   # V5.9: 2% lewat batas -> 1%, tetap aktif
    assert analyze(rec(100000, 0, 600))['proposed_pct'] == 2                           # rugi Rp1.400 (1,4%) <= 1,5%
    assert analyze(rec(100000, 0, 400))['proposed_pct'] == 1                           # V5.9: 2% rugi 1,6% > 1,5% -> pakai 1%
    assert analyze(rec(100000, 3, 400))['status'] == 'TURUNKAN'                        # margin positif tidak dinonaktifkan
    # Komisi awal 3% dengan margin Rp2.000 -> turun ke 2% (impas)
    out = analyze(rec(100000, 3, 2000)); assert out['status'] == 'TURUNKAN' and out['proposed_pct'] == 2
    # Margin minus -> nonaktif
    assert analyze(rec(100000, 0, -500))['status'] == 'REVIEW NONAKTIF'

if __name__ == '__main__':
    test_examples(); test_random()
    print('Semua tes lulus.')
