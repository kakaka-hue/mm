#!/usr/bin/env python3
"""国土数値情報のバス停留所(P11-22_40)・バスルート(N07-22_40)から data/bus.json を作る。追加ライブラリ不要。

  python tools/make_bus.py <展開したフォルダ>

<展開したフォルダ> の下に P11/P11-22_40_GML/P11-22_40.xml と N07/N07-22_40_GML/N07-22_40.xml がある前提。
入手元: https://nlftp.mlit.go.jp/ksj/gmlmeta/data/P11/ ・ N07/ （令和4年度、福岡県）

出力 data/bus.json
  sys : 系統名の一覧
  op  : 事業者名の一覧
  st  : [経度, 緯度, 停留所名, 事業者の番号, [系統の番号...]]
  rt  : [系統数, [経度×1e5, 緯度×1e5, 差分, 差分, ...]]
        系統数＝区間の両端の停留所に共通する系統の数。
        交差点で切れていて両端の停留所がそろわない区間は、つながる区間から推定。それでも分からなければ 0。
町丁データの範囲（＋約2km）に入るものだけを残す。
"""
import sys, re, json, math, pathlib

R = pathlib.Path(__file__).resolve().parent.parent
raw = pathlib.Path(sys.argv[1])
p = (raw / 'P11/P11-22_40_GML/P11-22_40.xml').read_text(encoding='utf-8')
n = (raw / 'N07/N07-22_40_GML/N07-22_40.xml').read_text(encoding='utf-8')

T = json.loads((R / 'data/towns.json').read_text(encoding='utf-8'))
M = 0.02
X0 = min(t['bb'][0] for t in T) - M; Y0 = min(t['bb'][1] for t in T) - M
X1 = max(t['bb'][2] for t in T) + M; Y1 = max(t['bb'][3] for t in T) + M
inside = lambda x, y: X0 <= x <= X1 and Y0 <= y <= Y1

# ---- 停留所 ----
pts = {k: tuple(map(float, v.split())) for k, v in re.findall(r'<gml:Point gml:id="(n\d+)">\s*<gml:pos>([^<]+)</gml:pos>', p)}
allstops = []  # (lng, lat, 名前, 事業者, {系統名})
for body in re.findall(r'<ksj:BusStop gml:id="[^"]+">(.*?)</ksj:BusStop>', p, re.S):
    lat, lng = pts[re.search(r'xlink:href="#(n\d+)"', body).group(1)]
    allstops.append((lng, lat, re.search(r'<ksj:bsn>([^<]*)', body).group(1), re.search(r'<ksj:boc>([^<]*)', body).group(1), set(re.findall(r'<ksj:brn>([^<]*)', body))))

# 端点から停留所をさがすための格子（約110m）
G = {}
cell = lambda x, y: (int(x * 1000), int(y * 1000))
for i, s in enumerate(allstops):
    G.setdefault(cell(s[0], s[1]), []).append(i)
KX = 111320 * math.cos(math.radians(33.6)); KY = 110940

def stop_near(x, y, lim=25):
    cx, cy = cell(x, y); best = None; bd = lim
    for dx in (-1, 0, 1):
        for dy in (-1, 0, 1):
            for i in G.get((cx + dx, cy + dy), ()):
                s = allstops[i]; d = math.hypot((s[0] - x) * KX, (s[1] - y) * KY)
                if d < bd: bd = d; best = i
    return best

# ---- ルート ----
def simplify(P, tol=3.0):
    """Douglas-Peucker（メートル）"""
    if len(P) < 3: return P
    keep = [False] * len(P); keep[0] = keep[-1] = True; st = [(0, len(P) - 1)]
    while st:
        a, b = st.pop(); ax, ay = P[a][0] * KX, P[a][1] * KY; bx, by = P[b][0] * KX, P[b][1] * KY
        L = math.hypot(bx - ax, by - ay); md = 0; mi = -1
        for i in range(a + 1, b):
            qx, qy = P[i][0] * KX, P[i][1] * KY
            d = abs((bx - ax) * (ay - qy) - (ax - qx) * (by - ay)) / L if L else math.hypot(qx - ax, qy - ay)
            if d > md: md = d; mi = i
        if md > tol: keep[mi] = True; st += [(a, mi), (mi, b)]
    return [q for q, k in zip(P, keep) if k]

rt = []; seen = set()
for body in re.findall(r'<gml:posList>(.*?)</gml:posList>', n, re.S):
    v = list(map(float, body.split())); P = [(v[i + 1], v[i]) for i in range(0, len(v), 2)]
    if not any(inside(x, y) for x, y in P): continue
    a = stop_near(*P[0]); b = stop_near(*P[-1])
    k = len(allstops[a][4] & allstops[b][4]) if a is not None and b is not None else 0
    k = k or None  # 分からない区間は、あとで隣の区間から埋める
    Q = [(round(x * 1e5), round(y * 1e5)) for x, y in simplify(P)]
    Q = [q for i, q in enumerate(Q) if i == 0 or q != Q[i - 1]]
    if len(Q) < 2: continue
    key = (min(Q[0], Q[-1]), max(Q[0], Q[-1]), len(Q))  # 上り下りの重なりは1本に
    if key in seen:
        continue
    seen.add(key)
    flat = [Q[0][0], Q[0][1]]
    for i in range(1, len(Q)): flat += [Q[i][0] - Q[i - 1][0], Q[i][1] - Q[i - 1][1]]
    rt.append([k, flat, Q[0], Q[-1]])

# 交差点で切れていて停留所が片方にしか無い区間：両端それぞれで、つながる区間のいちばん多い系統数を見て、小さいほうを採る
node = {}
for i, r in enumerate(rt):
    node.setdefault(r[2], []).append(i); node.setdefault(r[3], []).append(i)
nfill = 0
for final in (False, True):
    while True:
        upd = []
        for i, r in enumerate(rt):
            if r[0] is not None: continue
            c = [max((rt[j][0] for j in node[e] if j != i and rt[j][0] is not None), default=None) for e in (r[2], r[3])]
            c = [x for x in c if x is not None]
            if len(c) == 2 or (final and c): upd.append((i, min(c)))
        if not upd: break
        for i, k in upd: rt[i][0] = k
        nfill += len(upd)
rt = [[r[0] or 0, r[1]] for r in rt]

# ---- 書き出し ----
sysn = {}; opn = {}; st = []
for lng, lat, name, op, ss in allstops:
    if not inside(lng, lat): continue
    st.append([round(lng, 5), round(lat, 5), name, opn.setdefault(op, len(opn)), sorted(sysn.setdefault(s, len(sysn)) for s in ss)])
out = {'sys': list(sysn), 'op': list(opn), 'st': st, 'rt': rt}
f = R / 'data/bus.json'
f.write_text(json.dumps(out, ensure_ascii=False, separators=(',', ':')), encoding='utf-8', newline='\n')
ks = [r[0] for r in rt]
print('隣から埋めた区間', nfill)
print('停留所', len(st), '区間', len(rt), '系統', len(sysn), '事業者', len(opn), 'バイト', f.stat().st_size)
print('区間の系統数 0:', ks.count(0), '1-4:', sum(1 <= k < 5 for k in ks), '5-9:', sum(5 <= k < 10 for k in ks), '10-19:', sum(10 <= k < 20 for k in ks), '20以上:', sum(k >= 20 for k in ks))
