import json, io
import numpy as np
import openpyxl
D = {}
EXPECT = {'basic': 380, 'small': 165, 'mid': 83, 'large': 33}

def emit(x):
    return json.dumps(x, ensure_ascii=False, allow_nan=False)

def initialize(level, raw):
    wb = openpyxl.load_workbook(io.BytesIO(bytes(raw)), read_only=True, data_only=True)
    book = {s: list(wb[s].values) for s in wb.sheetnames}
    wb.close()
    base = book['국산투입계수(Ad)']
    codes = [str(c) for c in base[4][2:] if c is not None and not str(c).startswith('9')]
    if len(codes) != EXPECT[level] or len(set(codes)) != len(codes):
        raise ValueError('%s 파일의 부문 수가 %d개가 아닙니다(읽은 수: %d). 올바른 파일인지 확인하세요.' % (level, EXPECT[level], len(codes)))
    nm = {str(r[0]): str(r[1]) for r in base[6:] if r and r[0] is not None}
    names = [nm[c] for c in codes]
    def matrix(s):
        rows = book[s]
        ri = {str(r[0]): i for i, r in enumerate(rows) if r and r[0] is not None}
        ci = {str(c): i for i, c in enumerate(rows[4])}
        a = np.array([[rows[ri[c]][ci[k]] for k in codes] for c in codes], dtype=float)
        if not np.isfinite(a).all(): raise ValueError(s + ': 비수치 또는 결측 데이터')
        return a
    L = matrix('생산유발계수'); M = matrix('수입유발계수'); V = matrix('부가가치유발계수')
    ad = matrix('국산투입계수(Ad)'); am = matrix('수입투입계수(Am)')
    rows = book['총투입계수(A)']; ci = {str(c): i for i, c in enumerate(rows[4])}
    vr = next(r for r in rows if r and str(r[0]) == '9690')
    v = np.array([vr[ci[c]] for c in codes], dtype=float)
    I = np.eye(len(codes))
    residuals = {'생산': float(np.max(np.abs((I - ad) @ L - I))),
                 '수입': float(np.max(np.abs(am @ L - M))),
                 '부가가치': float(np.max(np.abs(v[:, None] * L - V)))}
    if max(residuals.values()) >= 1e-8: raise ValueError('계수 검증 실패: ' + str(residuals))
    D[level] = dict(book=book, codes=codes, names=names, L=L, M=M, V=V, Ad=ad)
    return emit({'sectors': [{'code': c, 'name': n} for c, n in zip(codes, names)],
                 'sheets': list(book), 'residuals': residuals})

HIER = {}
LEVELS = ('basic', 'small', 'mid', 'large')
_HI = {'small': 0, 'mid': 1, 'large': 2}
ITEM_SHEET = '최종수요 항목별 생산유발액'

def load_class(raw):
    wb = openpyxl.load_workbook(io.BytesIO(bytes(raw)), read_only=True, data_only=True)
    rows = list(wb[wb.sheetnames[0]].values); wb.close()
    cur = [None, None, None]; curc = [None, None, None]; out = {}; hier = {}
    for r in rows[3:]:
        if r[0] is None or not str(r[0]).isdigit(): continue
        for k in range(3):
            if r[2 + 2 * k] is not None: cur[k] = r[3 + 2 * k]; curc[k] = str(r[2 + 2 * k])
        out[str(r[0])] = ' > '.join(str(x).strip() for x in (cur[2], cur[1], cur[0]) if x)
        if not str(r[0]).startswith('9'): hier[str(r[0])] = tuple(curc)
    HIER.clear(); HIER.update(hier)
    return emit(out)

def explore(level, sheet, rowcode):
    rows = D[level]['book'][sheet]
    choices = [{'code': str(r[0]), 'name': str(r[1])} for r in rows[6:] if len(r) > 1 and r[0] is not None and r[1] is not None]
    chosen = next((r for r in rows[6:] if str(r[0]) == rowcode), None)
    if chosen is None: chosen = next(r for r in rows[6:] if r[0] is not None and r[1] is not None)
    cells = []
    for i in range(2, len(rows[4])):
        if rows[4][i] is None: continue
        val = chosen[i] if i < len(chosen) else None
        if isinstance(val, (float, int)): val = float(val)
        elif val is not None: val = str(val)
        cells.append({'code': str(rows[4][i]), 'name': str(rows[5][i] or ''), 'value': val})
    return emit({'rows': choices, 'selected': str(chosen[0]), 'name': str(chosen[1]),
                 'unit': str(rows[3][0] or '係数').replace('係数', '계수 / 비율: 행·열 명칭 확인'), 'cells': cells})

def _demand(level, payload):
    codes = D[level]['codes']; f = np.zeros(len(codes))
    for s in json.loads(payload):
        a = float(s['amount'])
        if not np.isfinite(a) or a < 0: raise ValueError('수요 증가액은 유한한 0 이상의 수여야 합니다.')
        f[codes.index(s['code'])] += a
    if not f.sum() > 0: raise ValueError('한 산업 이상의 양의 수요 증가액을 입력하세요.')
    return f

def ripple(level, payload, rounds=7):
    d = D[level]; f = _demand(level, payload); total = float((d['L'] @ f).sum())
    cur = f.copy(); cum = 0.0; out = []
    for k in range(rounds + 1):
        cum += float(cur.sum()); idx = np.argsort(-cur)[:3]
        out.append({'round': k, 'total': float(cur.sum()), 'cumulative': cum,
                    'top': [{'name': d['names'][i], 'amount': float(cur[i])} for i in idx if cur[i] > 0]})
        cur = d['Ad'] @ cur
    return emit({'rounds': out, 'total': total, 'demand': float(f.sum()), 'rest': total - cum})

def simulate(level, payload):
    d = D[level]; codes = d['codes']; f = _demand(level, payload)
    x = d['L'] @ f; m = d['M'] @ f; v = d['V'] @ f
    result = [{'code': c, 'name': n, 'production': float(a), 'imports': float(b), 'valueAdded': float(e)}
              for c, n, a, b, e in zip(codes, d['names'], x, m, v)]
    result.sort(key=lambda r: r['production'], reverse=True)
    return emit({'demand': float(f.sum()), 'production': float(x.sum()), 'imports': float(m.sum()),
                 'valueAdded': float(v.sum()), 'multiplier': float(x.sum() / f.sum()), 'rows': result})

def _scale(level):
    """산업별 총산출(백만원): '최종수요 항목별 생산유발액' 시트의 최종수요계 열."""
    rows = D[level]['book'][ITEM_SHEET]
    hdr = [str(x or '').replace('\n', '').strip() for x in rows[5]]
    tot = next(i for i in range(2, len(hdr)) if hdr[i] == '최종수요계')
    codes = set(D[level]['codes'])
    return {str(r[0]): float(r[tot] or 0) for r in rows[6:] if r and r[0] is not None and str(r[0]) in codes}

def _kind(b, f):
    if b >= 1 and f >= 1: return '전·후방 연쇄 산업'
    if b >= 1: return '후방연쇄 중심(수요 견인)'
    if f >= 1: return '전방연쇄 중심(공급 기반)'
    return '독립적 산업'

def _linkage_rows(level):
    d = D[level]; L = d['L']
    col = L.sum(axis=0); row = L.sum(axis=1)
    back = col / col.mean(); fwd = row / row.mean()
    sc = _scale(level)
    return [{'code': c, 'name': n, 'backward': float(b), 'forward': float(f), 'type': _kind(b, f),
             'scale': sc.get(c, 0.0)}
            for c, n, b, f in zip(d['codes'], d['names'], back, fwd)]

def linkage(level):
    return emit({'rows': _linkage_rows(level)})

def profile(level):
    """산업별 연쇄효과·규모·유발계수·최종수요 의존도(소비·투자·수출 비중, 생산유발액 기준)."""
    d = D[level]; rows = d['book'][ITEM_SHEET]
    hdr = [str(x or '').replace('\n', '').strip() for x in rows[5]]
    idx = {'cons': [], 'inv': [], 'exp': [], 'tot': []}
    for i in range(2, len(hdr)):
        h = hdr[i]
        if not h: continue
        if h == '최종수요계': idx['tot'].append(i)
        elif '수출' in h: idx['exp'].append(i)
        elif '소비' in h: idx['cons'].append(i)
        elif any(k in h for k in ('자본형성', '재고', '귀중품')): idx['inv'].append(i)
    if not all(idx.values()): raise ValueError('최종수요 항목 열을 찾지 못했습니다: ' + str(hdr))
    fd = {}
    for r in rows[6:]:
        if r and r[0] is not None: fd[str(r[0])] = r
    mc = d['M'].sum(axis=0); vc = d['V'].sum(axis=0)
    link = {r['code']: r for r in _linkage_rows(level)}
    out = []
    for k, (c, n) in enumerate(zip(d['codes'], d['names'])):
        r = fd[c]; g = lambda cols: sum(float(r[i] or 0) for i in cols)
        tot = g(idx['tot'])
        out.append({'code': c, 'name': n, 'scale': tot,
                    'backward': link[c]['backward'], 'forward': link[c]['forward'], 'type': link[c]['type'],
                    'mCoef': float(mc[k]), 'vCoef': float(vc[k]),
                    'cons': g(idx['cons']) / tot if tot > 0 else None,
                    'inv': g(idx['inv']) / tot if tot > 0 else None,
                    'exp': g(idx['exp']) / tot if tot > 0 else None})
    return emit({'rows': out, 'identity': float(np.max(np.abs(mc + vc - 1)))})

def _parent_map(fine, coarse):
    if not HIER: raise ValueError('부문분류표(classification.xlsx)를 불러오지 못해 분류 간 비교를 할 수 없습니다.')
    key = lambda lv, b: b if lv == 'basic' else HIER[b][_HI[lv]]
    parent = {}
    for b in HIER:
        kf, kc = key(fine, b), key(coarse, b)
        if parent.setdefault(kf, kc) != kc: raise ValueError('분류표에서 %s 부문이 서로 다른 상위 부문에 속합니다.' % kf)
    return parent

def level_summary():
    out = []
    for lv in LEVELS:
        if lv not in D: continue
        rows = _linkage_rows(lv); L = D[lv]['L']
        core = sorted([r for r in rows if r['backward'] >= 1 and r['forward'] >= 1],
                      key=lambda r: -(r['backward'] + r['forward']))
        out.append({'level': lv, 'n': len(rows), 'core': len(core), 'meanMultiplier': float(L.sum(axis=0).mean()),
                    'coreTop': [r['name'] for r in core[:6]]})
    return emit({'rows': out})

def compare(fine, coarse):
    """세부 분류에서 '전·후방 연쇄 산업'이던 부문이 상위 분류에서도 핵심으로 판정되는지(유지/소실/편입)."""
    if fine not in D or coarse not in D: raise ValueError('두 분류를 모두 불러온 뒤 비교하세요.')
    if LEVELS.index(coarse) <= LEVELS.index(fine): raise ValueError('상위 분류는 세부 분류보다 큰 눈금이어야 합니다.')
    parent = _parent_map(fine, coarse)
    lf = _linkage_rows(fine); lc = {r['code']: r for r in _linkage_rows(coarse)}
    core = lambda r: r['backward'] >= 1 and r['forward'] >= 1
    rows = []; n_core = kept = lost = promoted = 0
    for r in lf:
        p = lc[parent[r['code']]]
        if core(r):
            n_core += 1
            if core(p): kept += 1; status = '유지'
            else: lost += 1; status = '소실'
        elif core(p): promoted += 1; status = '편입'
        else: continue
        rows.append({'code': r['code'], 'name': r['name'], 'backward': r['backward'], 'forward': r['forward'],
                     'scale': r['scale'], 'pcode': p['code'], 'pname': p['name'], 'pback': p['backward'],
                     'pfwd': p['forward'], 'status': status})
    return emit({'fine': fine, 'coarse': coarse, 'nFine': len(lf), 'nCoarse': len(lc),
                 'coreFine': n_core, 'coreCoarse': sum(1 for r in lc.values() if core(r)),
                 'kept': kept, 'lost': lost, 'promoted': promoted, 'rows': rows})

def demand_items(level, code):
    book = D[level]['book']; out = {}
    for key, s in (('production', '최종수요 항목별 생산유발액'), ('imports', '최종수요 항목별 수입유발액'),
                   ('valueAdded', '최종수요 항목별 부가가치유발액')):
        rows = book[s]
        r = next(r for r in rows[6:] if r and str(r[0]) == code)
        n = len([c for c in rows[4][2:] if c is not None])
        out[key] = [float(x or 0) for x in r[2:2 + n]]
        names = [str(x or '').replace('\n', '') for x in rows[5][2:2 + n]]
    return emit({'items': names, **out})
