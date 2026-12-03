# -*- coding: utf-8 -*-
"""2. 液体の粘性率 ＋ 3. 風洞によるベルヌーイの定理 — 報告書（Word・PDF）とデータ用 Excel の生成。 python3 build.py
グラフは Excel のグラフ（点のみ），数式は Word の数式，文中の物理量は斜体。"""
import io
import math
import os
import subprocess
import sys

import numpy as np
import openpyxl
from openpyxl import Workbook
from openpyxl.chart import Reference, Series
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "report_optics"))
import common as C  # noqa: E402
from common import body, eq, heading, item, nxt, table  # noqa: E402

C.MATH[0] = "omml"
C.ITALIC[0] = True

META = {"kai": "10", "date": "2026年12月2日", "submit": "2026年12月7日", "han": "D班", "name": "森木崇允", "grade": "1",
        "student_id": "4326091",
        "coworkers": [("石井真人", "4326007"), ("木元喜紹", "4326029"), ("陶山稜平", "4326051"),
                      ("林田知子", "4326071")]}
IMG = os.path.join(HERE, "img")
fig = lambda n: os.path.join(IMG, n)  # noqa: E731
G = 9.8

wb_in = openpyxl.load_workbook(os.path.join(HERE, "data", "fluid.xlsx"), data_only=True)
wv, wp, wvt = wb_in["粘性率"], wb_in["ピトー管"], wb_in["ベンチュリ管"]
col = lambda w, c, a, b: [w[f"{c}{r}"].value for r in range(a, b + 1)]  # noqa: E731

# ================================================================ 粘性率
LEN = col(wv, "C", 5, 9)              # 毛細管の長さ [cm]
HH = col(wv, "D", 5, 9)               # 水面の高さ h [cm]
B0 = col(wv, "G", 5, 9)               # ビーカー（前）[g]
B1 = col(wv, "H", 5, 9)               # ビーカー（後）[g]
MW = [b - a for a, b in zip(B0, B1)]  # 水量 [g]
TW = col(wv, "J", 5, 9)               # 水温 [℃]
R_CAP = 0.200e-3                      # 毛細管の内半径 [m]（実験書の値）
T_FLOW = 300.0                        # 流出時間 [s]
l_m = np.mean(LEN) / 100
Tm = np.mean(TW)
RHO_W = 998.405 + (998.203 - 998.405) * (Tm - 19)          # 水の密度（理科年表，19→20 ℃ を直線補間）
ETA_TH = 1.0299e-3 + (1.0016e-3 - 1.0299e-3) * (Tm - 19)    # 水の粘性率の文献値


def eta(m_g, h_cm):
    return math.pi * R_CAP ** 4 * RHO_W ** 2 * G * (h_cm / 100) * T_FLOW / (8 * (m_g / 1000) * l_m)


def prob_err(vals):
    v = np.array(vals)
    return 0.741 * math.sqrt(((v - v.mean()) ** 2).sum() / (len(v) * (len(v) - 1)))


def analyse(idx):
    m = [MW[i] / 1000 for i in idx]
    h = [HH[i] / 100 for i in idx]
    mm, hm = np.mean(m), np.mean(h)
    e = eta(mm * 1000, hm * 100)
    eh, em = prob_err(h), prob_err(m)
    E = e * math.sqrt((eh / hm) ** 2 + (em / mm) ** 2)
    return dict(m=m, h=h, mm=mm, hm=hm, eta=e, eh=eh, em=em, E=E)


ALL = analyse(range(5))
EX1 = analyse(range(1, 5))
EACH = [eta(MW[i], HH[i]) for i in range(5)]
Qv = EX1["mm"] / RHO_W / T_FLOW
v_mean = Qv / (math.pi * R_CAP ** 2)
RE = RHO_W * v_mean * 2 * R_CAP / ETA_TH

# ================================================================ ピトー管・ベンチュリ管
RHO_A = 1.23
gV = col(wp, "B", 5, 13)              # 電圧 [V]
RPM = col(wp, "C", 5, 13)
PT = col(wp, "D", 5, 13)              # 傾斜倍率
P0 = col(wp, "E", 5, 13)
P1 = col(wp, "F", 5, 13)
P_h = [(b - a) / k * 10 for a, b, k in zip(P0, P1, PT)]           # mmH2O
P_dp = [h * 1e-3 * 1000 * 9.81 for h in P_h]                       # Pa
P_v = [math.sqrt(2 * p / RHO_A) for p in P_dp]
VT = col(wvt, "D", 5, 13)
V0 = col(wvt, "E", 5, 13)
V1r = col(wvt, "F", 5, 13)
V_h = [(b - a) / k * 10 for a, b, k in zip(V0, V1r, VT)]
V_dp = [h * 1e-3 * 1000 * 9.81 for h in V_h]
S1, S5 = 7.0e-3, 1.25e-3
V5 = [S1 * math.sqrt(2 * p / (RHO_A * (S1 ** 2 - S5 ** 2))) for p in V_dp]
V1 = [v * S5 / S1 for v in V5]
QQ = [S1 * v for v in V1]                                          # m^3/s
# 回転数と流速の比例（原点を通る直線，0 rpm を除く）
nz = [i for i, r in enumerate(RPM) if r > 0]
kp = sum(RPM[i] * P_v[i] for i in nz) / sum(RPM[i] ** 2 for i in nz)
kv = sum(RPM[i] * V1[i] for i in nz) / sum(RPM[i] ** 2 for i in nz)
R2p = np.corrcoef([RPM[i] for i in nz], [P_v[i] for i in nz])[0, 1] ** 2
R2v = np.corrcoef([RPM[i] for i in nz], [V1[i] for i in nz])[0, 1] ** 2
# 流量と √(ΔP)
sq = [math.sqrt(p) for p in V_dp]
kq = sum(sq[i] * QQ[i] for i in nz) / sum(sq[i] ** 2 for i in nz)
CQ = S1 * S5 * math.sqrt(2 / (RHO_A * (S1 ** 2 - S5 ** 2)))
i80 = len(RPM) - 1
RATIO = V1[i80] / P_v[i80]


# ================================================================ Excel グラフ（既定の見た目，点のみ）
def scatter(rows, cols, names, xt, yt, xr=None, yr=None, fmt=None, h=9):
    ws = C.new_sheet("data")
    for r in rows:
        ws.append(list(r))
    ch = C.base_chart(xt, yt, h=h)
    colors = [C.BLUE, C.ORANGE, C.GRAY]
    syms = ["circle", "square", "triangle"]
    n = len(rows)
    for k, ((xc, yc), name) in enumerate(zip(cols, names)):
        s = Series(Reference(ws, min_col=yc, min_row=2, max_row=n), Reference(ws, min_col=xc, min_row=2, max_row=n),
                   title=name)
        s.marker = C.marker(syms[k], 7, colors[k])
        C.line(s, none=True)
        ch.series.append(s)
    if len(names) == 1:
        ch.legend = None
    if xr:
        ch.x_axis.scaling.min, ch.x_axis.scaling.max, ch.x_axis.majorUnit = xr
    if yr:
        ch.y_axis.scaling.min, ch.y_axis.scaling.max, ch.y_axis.majorUnit = yr
    if fmt:
        ch.y_axis.number_format = fmt
    return C.native(ws, ch, "H2")


# ================================================================ 文書
C.new_doc(os.path.join(HERE, "img_eq"))
C.cover(META, "液体の粘性率\n風洞によるベルヌーイの定理")


def title(t):
    C.para(t, size=14, bold=True, align=C.CENTER, ea=C.HEAD, latin=C.HEAD, sa=10)


# ################################################################ 粘性率
C.set_part("")
title("液体の粘性率")
heading("1．目的")
body("流体（液体と気体）は形を自由に変えられる物質であり，水のように体積がほとんど変わらないものを非圧縮性流体，空気の"
     "ように体積が変わりやすいものを圧縮性流体という．流体は変形するとき，その変形をさまたげる抵抗（粘性抵抗）を示す．"
     "粘性を無視できる流体を完全流体（理想流体），粘性を考える流体を粘性流体という．本実験では，細い毛細管の中を流れる"
     "水の量を測定し，水の粘性率を求める．")
heading("2．理論")
heading("2.1　粘性率", 2)
f1 = nxt("fig")
body("流れの向きに垂直な向き（*z* 方向）に速度 *v* が変化しているとき，速さの違う層の境界には，速度の差を小さくする"
     "向きに接線方向の力（内部摩擦力）がはたらく．境界の面積を *S* とすると，その力 *F* は")
e1 = eq(r"F=-\eta S\dfrac{dv}{dz}")
body("で表される．比例定数 *η* を粘性率といい，流体の種類と温度で決まる．")
heading("2.2　毛細管の中の流れ（Hagen–Poiseuille の法則）", 2)
body(f"内半径 *r*，長さ *l* の細い管の中を粘性流体がゆっくり流れると，流れは層流になる．管の壁では流体は付着して動かず，"
     f"内側の層ほど速く流れ，中心が最も速い．図{f1}のように，管と同じ軸をもつ半径 *z* の円筒状の層を考える．半径 *z* の"
     f"面にはたらく粘性力を *F*，半径 *z*＋*dz* の面では －(*F*＋(*dF*/*dz*)*dz*) とする．管の両端の圧力差を *P* とすると，"
     f"厚さ *dz* の層の両端面にはたらく力は 2π*z*·*dz*·*P* である．流れは定常なので力がつり合い")
eq(r"F-\left(F+\dfrac{dF}{dz}dz\right)+2\pi z\,dz\,P=0\quad\Rightarrow\quad\dfrac{dF}{dz}=2\pi zP", numbered=False)
body("より *F*＝*c*＋π*Pz*² となる．一方，式(1)で面積を 2π*zl* とすると *F*＝－*η*·2π*zl*·(*dv*/*dz*) であり，中心 *z*＝0 で"
     "*dv*/*dz*＝0 だから *c*＝0 となる．よって")
eq(r"\dfrac{dv}{dz}=-\dfrac{P}{2\eta l}z", numbered=False)
body("を積分し，管の壁 *z*＝*r* で *v*＝0 とすると，流速の分布は")
e2 = eq(r"v=\dfrac{P}{4\eta l}\left(r^2-z^2\right)")
body("となり，管の中心で最大の回転放物面の形になる．時間 *t* の間に管を流れる体積 *V* は")
eq(r"V=\int_0^r2\pi z\,dz\cdot v\cdot t=\int_0^r2\pi z\cdot\dfrac{P}{4\eta l}\left(r^2-z^2\right)t\,dz"
   r"=\dfrac{\pi Pr^4t}{8\eta l}", numbered=False)
body("である．流れ出た水の質量を *m*，水の密度を *ρ* とすると *V*＝*m*/*ρ*，水面の高さを *h* とすると *P*＝*ρgh* なので")
e3 = eq(r"\eta=\dfrac{\pi r^4\rho^2ght}{8ml}\ \ [\text{kg/(m}\cdot\text{s)}]")
body("となる．これを Hagen–Poiseuille の法則という．*η* は *r* の4乗に比例するので，内半径の精度が結果を大きく左右する．")
C.figure(fig("v_model.png"), "粘性流体の速度の計算モデル（指導書[1]より）", f1, 80)
heading("3．使用器具")
body("水槽（2槽），水準器，ピンチコック，ビーカー，毛細管，電子天秤，温度計，定規，ストップウォッチ．")
heading("4．実験方法")
f2 = nxt("fig")
body(f"図{f2}の装置を用いた．水槽 A から水槽 B に水を送り続け，B の中のガラス管 C からあふれさせることで，B の水面の"
     f"高さを一定に保ち，毛細管 E にかかる圧力を一定にした．以下の①〜⑥を5回繰り返した．")
for s_ in ["①　ビーカーを洗って乾かし，電子天秤で質量を量った．毛細管の内面を水で洗い，長さを測った．",
           "②　毛細管を水槽 B のビニルチューブに差し込んだ．",
           "③　水準器で毛細管が水平であることを確かめ，毛細管の中心軸から水面までの高さ *h* を測った．",
           "④　ピンチコック G，H を開いて水を流し，最初の一滴がビーカーに落ちた時点からストップウォッチで5分間計った．",
           "⑤　5分たったらピンチコックを閉め，ビーカーごと質量を量って，流れ出た水の質量 *m* を求めた．",
           "⑥　水温を測った．"]:
    item(s_, left=0)
C.figure(fig("v_app.png"), "実験装置（指導書[1]より）", f2, 80)
heading("5．実験結果")
t1 = nxt("tab")
body(f"測定結果を表{t1}に示す．")
table("毛細管の長さ，水面の高さ，流出した水量と水温", t1,
      ["回", "毛細管の長さ [cm]", "水面の高さ *h* [cm]", "ビーカー（前）[g]", "ビーカー（後）[g]", "水量 *m* [g]", "水温 [℃]"],
      [[str(i + 1), f"{a:.1f}", f"{b:.1f}", f"{c:.3f}", f"{d:.3f}", f"{e:.3f}", f"{t:.1f}"]
       for i, (a, b, c, d, e, t) in enumerate(zip(LEN, HH, B0, B1, MW, TW))] +
      [["平均", f"{np.mean(LEN):.2f}", f"{np.mean(HH):.2f}", "", "", f"{np.mean(MW):.3f}", f"{Tm:.2f}"]],
      [12, 26, 26, 26, 26, 22, 18], size=8.5)
body(f"1回目の水量（{MW[0]:.3f} g）は，2〜5回目（{min(MW[1:]):.3f}〜{max(MW[1:]):.3f} g）より約"
     f"{(1 - MW[0] / np.mean(MW[1:])) * 100:.0f} %も少なかった．同じ条件で5分間流しているので，この差は偶然のばらつきとは"
     f"考えにくい．1回目は流し始めに毛細管やチューブの中に気泡が残っていたなど，流れが安定する前に計測を始めた可能性が高い．"
     f"そこで，指導書どおり5回の平均を用いた結果と，1回目を除いた4回の平均を用いた結果の両方を示す．")
f3 = nxt("fig")
body(f"各回の測定値から式({e3})で求めた粘性率を図{f3}に示す．")
C.chart_figure(scatter([("回", "η")] + [(i + 1, e * 1e3) for i, e in enumerate(EACH)], [(1, 2)], ["各回の粘性率"],
                       "測定回", "粘性率 η [×10⁻³ kg/(m·s)]", (0, 6, 1), (0.8, 1.8, 0.2)),
               "各回の測定値から求めた粘性率", f3, 110)
body(f"図{f3}より，2〜5回目の粘性率は{min(EACH[1:]) * 1e3:.3f}〜{max(EACH[1:]) * 1e3:.3f}×10⁻³ kg/(m·s) とよくそろって"
     f"いるが，1回目だけが{EACH[0] * 1e3:.2f}×10⁻³ kg/(m·s) と大きく外れている．")
heading("5.1　粘性率の計算", 2)
body(f"毛細管の内半径は *r*＝0.200 mm，流出時間は *t*＝300 s とした．平均水温{Tm:.1f} ℃での水の密度は理科年表より "
     f"*ρ*＝{RHO_W / 1000:.5f}×10³ kg/m³，*l*＝{l_m:.4f} m である．")
for lab, d in (("(a) 5回の平均を用いた場合", ALL), ("(b) 1回目を除いた4回の平均を用いた場合", EX1)):
    heading(lab, 3)
    body(f"*h*＝{d['hm']:.4f} m，*m*＝{d['mm'] * 1e3:.4f}×10⁻³ kg を式({e3})に代入すると")
    eq(rf"\eta=\dfrac{{\pi\times(2.00\times10^{{-4}})^4\times({RHO_W / 1000:.5f}\times10^3)^2\times9.8\times{d['hm']:.4f}\times300}}"
       rf"{{8\times{d['mm'] * 1e3:.4f}\times10^{{-3}}\times{l_m:.4f}}}\simeq{C.tsci(d['eta'])}\ \text{{kg/(m}}\cdot\text{{s)}}",
       numbered=False, size=10.5)
    body("となる．誤差の伝わり方から，*h* と *m* の確率誤差 *ε*_{h}，*ε*_{m} を用いて")
    eq(rf"\varepsilon=0.741\sqrt{{\dfrac{{\sum v_i^2}}{{n(n-1)}}}},\qquad E_\eta=\eta\sqrt{{\left(\dfrac{{\varepsilon_h}}{{h}}\right)^2"
       rf"+\left(\dfrac{{\varepsilon_m}}{{m}}\right)^2}}", numbered=False)
    body(f"を計算すると，*ε*_{{h}}＝{C.sci(d['eh'])} m，*ε*_{{m}}＝{C.sci(d['em'])} kg，*E*_{{η}}＝{C.sci(d['E'])} kg/(m·s) "
         f"となり，")
    eq(rf"\eta=({d['eta'] * 1e3:.3f}\pm{d['E'] * 1e3:.3f})\times10^{{-3}}\ \text{{kg/(m}}\cdot\text{{s)}}", numbered=False)
    body("を得た．")
t2 = nxt("tab")
body(f"結果を表{t2}にまとめる．")
table("粘性率の結果", t2, ["", "粘性率 *η* [×10⁻³ kg/(m·s)]", "確率誤差 [×10⁻³]", "文献値との相対誤差 [%]"],
      [["5回の平均", f"{ALL['eta'] * 1e3:.3f}", f"{ALL['E'] * 1e3:.3f}", f"{(ALL['eta'] - ETA_TH) / ETA_TH * 100:+.1f}"],
       ["1回目を除く4回の平均", f"{EX1['eta'] * 1e3:.3f}", f"{EX1['E'] * 1e3:.3f}",
        f"{(EX1['eta'] - ETA_TH) / ETA_TH * 100:+.1f}"]], [40, 42, 30, 34])
body(f"文献値（{Tm:.1f} ℃で {ETA_TH * 1e3:.3f}×10⁻³ kg/(m·s)）と比べると，5回の平均では"
     f"{(ALL['eta'] - ETA_TH) / ETA_TH * 100:+.1f} %とずれが大きいが，1回目を除くと{(EX1['eta'] - ETA_TH) / ETA_TH * 100:+.1f} %"
     f"となり，文献値とよく一致した．また，1回目を除くと確率誤差も約{ALL['E'] / EX1['E']:.0f}分の1に小さくなった．")

# ################################################################ ベルヌーイ
C.doc.add_page_break()
C.set_part("")
title("風洞によるベルヌーイの定理")
heading("1．目的")
body("完全流体について成り立つベルヌーイの定理を理解し，それを利用したピトー管とベンチュリ管を使って，風洞の中の流速と流量を"
     "測定する．あわせて行った水の粘性率の測定と比べ，完全流体と粘性流体の違いについて理解を深める．")
heading("2．理論")
heading("2.1　ベルヌーイの定理", 2)
body("粘性がなく密度が変わらない流体の定常な流れでは，1本の流線に沿って")
b1 = eq(r"\dfrac{1}{2}\rho V^2+\rho gz+P=K")
body("が成り立つ．*ρ* は流体の密度，*V* は流速，*z* は基準面からの高さ，*P* は圧力，*K* は定数である．第1項は単位体積あたりの"
     "運動エネルギー（動圧），第2項は位置エネルギー，第3項は圧力（静圧）であり，この式は流体のエネルギー保存則を表している．")
heading("2.2　ピトー管", 2)
fb1 = nxt("fig")
body(f"図{fb1}のピトー管を流線に平行に置くと，先端の穴 B では流れがせき止められて *V*＝0 となり，側面の穴 A では流速 *V* の"
     f"まま流れる．A と B の高さは同じとみなせるので，式({b1})より")
b2 = eq(r"P_B=\dfrac{1}{2}\rho V^2+P_A")
body("となる．*P*_{B} を全圧という．圧力差 *P*_{B}－*P*_{A} を圧力計で測れば，空気の密度 *ρ* から流速 *V* が求まる．")
C.figure(fig("b_pitot.png"), "ピトー管の原理（指導書[2]より）", fb1, 70)
heading("2.3　傾斜管圧力計", 2)
body("圧力差は，傾けた細い管の中の水柱の長さで読む．管を傾けると，同じ高さの差でも管に沿った水柱の移動が大きくなるので，"
     "小さな圧力差を精度よく読める．水柱の高さの差 *h* は，読みの変化を傾斜倍率で割って求め，*P*_{B}－*P*_{A}＝*ρ*_{w}*gh* "
     "（*ρ*_{w}＝10³ kg/m³ は水の密度）とする．")
heading("2.4　ベンチュリ管", 2)
fb2 = nxt("fig")
body(f"図{fb2}のように断面積が変化する管（ベンチュリ管）では，1秒間に流れる流体の体積（流量）はどこでも等しいので，連続の式")
b3 = eq(r"V_AS_A=V_BS_B")
body(f"が成り立つ．*S* は断面積である．2点の圧力差を測り，式({b1})と({b3})を組み合わせれば流速と流量が求まる．"
     f"断面が細い所ほど流速が大きく，圧力は小さくなる．")
C.figure(fig("b_venturi.png"), "ベンチュリ管（指導書[2]より）", fb2, 70)
heading("3．使用器具")
body("風洞，AC 電圧計，スライダック，傾斜形圧力計，ピトー管，ベンチュリ管．")
heading("4．実験方法")
heading("(1)　ピトー管による流速と羽根の回転数の関係", 2)
for s_ in ["①　ピトー管の *P*_{A}，*P*_{B} の管を傾斜形圧力計に接続し，水柱の先端を 0 に合わせた．",
           "②　スライダックで風洞のモーターの電圧を 0〜80 V まで 10 V ずつ変え，圧力計の指示が安定してから，無風時の目盛 "
           "*h*_{0} と回転時の目盛 *h*' を読んだ．羽根の回転数は風洞に付いている「交流電圧－回転数」のグラフから読み取った．",
           "③　圧力差から式({b2})で流速を求めた．空気の密度は *ρ*＝1.23 kg/m³（20 ℃，1 気圧）とした．".replace("({b2})",
                                                                                         f"({b2})")]:
    item(s_, left=0)
heading("(2)　ベンチュリ管による流速と流量の関係", 2)
item("①　ベンチュリ管の1番目と5番目の孔の圧力差を，(1)と同様に電圧を変えながら測定した．断面積は *S*_{1}＝*S*_{B}＝7.0×10⁻³ m²，"
     "*S*_{5}＝*S*_{A}＝1.25×10⁻³ m² である．", left=0)
heading("5．実験結果")
heading("5.1　ピトー管", 2)
tb1 = nxt("tab")
body(f"ピトー管による測定結果を表{tb1}に示す．傾斜倍率は {PT[0]} である．")
table("ピトー管による測定結果", tb1,
      ["電圧 [V]", "回転数 [rpm]", "*h*_{0}", "*h*'", "*h* [mmH₂O]", "*P*_{B}－*P*_{A} [Pa]", "流速 *V* [m/s]"],
      [[f"{a}", f"{b}", f"{c:.2f}", f"{d:.2f}", f"{e:.3f}", f"{f_:.2f}", f"{g:.2f}"]
       for a, b, c, d, e, f_, g in zip(gV, RPM, P0, P1, P_h, P_dp, P_v)], [18, 22, 16, 16, 24, 28, 24], size=8.5)
fb3 = nxt("fig")
body(f"羽根の回転数と流速の関係を図{fb3}に示す．")
C.chart_figure(scatter([("rpm", "V")] + list(zip(RPM, P_v)), [(1, 2)], ["ピトー管"], "羽根の回転数 [rpm]",
                       "流速 V [m/s]", (0, 3500, 500), (0, 9, 1)), "羽根の回転数とピトー管で求めた流速の関係", fb3, 115)
body(f"図{fb3}より，回転数が大きいほど流速は大きくなった．原点を通る直線で近似すると *V*＝{kp * 1000:.3f}×10⁻³×(回転数) "
     f"（R²＝{R2p:.3f}）であり，おおむね比例しているが，2000 rpm 以下では点が直線より下にずれ，2000 rpm を超えると急に"
     f"大きくなる傾向がみられた．低い回転数では圧力差が 0.06〜0.6 mmH₂O と非常に小さく，読み取りの誤差が大きいことが"
     f"原因と考えられる．")
heading("5.2　ベンチュリ管", 2)
tb2 = nxt("tab")
body(f"ベンチュリ管による測定結果を表{tb2}に示す．傾斜倍率は {VT[0]} である．")
table("ベンチュリ管による測定結果", tb2,
      ["回転数 [rpm]", "*h*' ", "*h* [mmH₂O]", "*P*_{B}－*P*_{A} [Pa]", "*V*_{1} [m/s]", "*V*_{5} [m/s]",
       "流量 *S*_{1}*V*_{1} [×10⁻³ m³/s]"],
      [[f"{a}", f"{b:.1f}", f"{c:.1f}", f"{d:.1f}", f"{e:.2f}", f"{f_:.1f}", f"{g * 1e3:.1f}"]
       for a, b, c, d, e, f_, g in zip(RPM, V1r, V_h, V_dp, V1, V5, QQ)], [20, 14, 22, 26, 20, 20, 30], size=8.5)
fb4, fb5 = nxt("fig"), nxt("fig")
body(f"回転数と流速 *V*_{{1}}，*V*_{{5}} の関係を図{fb4}に，圧力差と流量の関係を図{fb5}に示す．")
C.chart_figure(scatter([("rpm", "V1", "V5")] + list(zip(RPM, V1, V5)), [(1, 2), (1, 3)],
                       ["V₁（太い所，孔1）", "V₅（細い所，孔5）"], "羽根の回転数 [rpm]", "流速 [m/s]",
                       (0, 3500, 500), (0, 100, 10)), "羽根の回転数とベンチュリ管で求めた流速の関係", fb4, 115)
C.chart_figure(scatter([("dP", "Q")] + [(p, q * 1e3) for p, q in zip(V_dp, QQ)], [(1, 2)], ["流量"],
                       "圧力差 P_B－P_A [Pa]", "流量 [×10⁻³ m³/s]", (0, 5000, 1000), (0, 120, 20)),
               "圧力差と流量の関係", fb5, 115)
body(f"図{fb4}より，細い所の流速 *V*_{{5}} は太い所の *V*_{{1}} の *S*_{{1}}/*S*_{{5}}＝{S1 / S5:.1f} 倍となっている（連続の式から"
     f"求めているので，この比は常に一定である）．断面積が小さい所ほど流れが速く，そのぶん圧力が下がるので，孔1と孔5の間に"
     f"圧力差が生じる．流速は回転数とともに大きくなり，原点を通る直線で近似すると"
     f"R²＝{R2v:.3f} とよく比例した．図{fb5}より，流量は圧力差が大きいほど大きくなるが，比例ではなく，圧力差が大きく"
     f"なるにつれて増え方がゆるやかになる曲線となった．これは，流量が圧力差の平方根に比例するためである（考察(2)）．")

# ################################################################ 考察
C.doc.add_page_break()
C.set_part("")
heading("6．考察")
heading("6.1　液体の粘性率について", 2)
heading("(1)　水の粘性率の文献値と相対誤差", 3)
body(f"理科年表によると，水の粘性率は 19 ℃で 1.0299×10⁻³ Pa·s，20 ℃で 1.0016×10⁻³ Pa·s である．平均水温 {Tm:.2f} ℃では，"
     f"直線補間により {ETA_TH * 1e3:.4f}×10⁻³ Pa·s となる（1 Pa·s＝1 kg/(m·s)）．測定値との相対誤差は，5回の平均で"
     f"{abs(ALL['eta'] - ETA_TH) / ETA_TH * 100:.1f} %，1回目を除いた4回の平均で{abs(EX1['eta'] - ETA_TH) / ETA_TH * 100:.1f} %"
     f"であった．水の粘性率は温度が 1 ℃上がると約 2.5 %小さくなるので，比較には水温をそろえることが重要である．")
heading("(2)　測定に起因する誤差以外の誤差の原因", 3)
body("目盛の読み取りなどの測定による誤差を除くと，次のような原因が考えられる．")
item(f"①　毛細管の内半径：式({e3})では *η* が *r*⁴ に比例するので，*r* が 1 %違うだけで *η* は 4 %変わる．本実験では指導書の "
     f"0.200 mm を用いたが，実際の毛細管の内径には製造上のばらつきがあり，管の中で一様でない可能性もある．4回の平均が文献値より"
     f"{(EX1['eta'] - ETA_TH) / ETA_TH * 100:.1f} %大きいことは，*r* が約{(EX1['eta'] / ETA_TH) ** 0.25 * 100 - 100:.1f} %大きい"
     f"だけで説明できる．", left=0)
item("②　出口での運動エネルギー：Hagen–Poiseuille の式は，圧力差がすべて粘性に打ち勝つために使われると考えている．実際には"
     "水面の高さによる圧力の一部は，毛細管から出る水の運動エネルギーにもなる（ハーゲンバッハの補正）．そのぶん粘性に使われる"
     "圧力差は *ρgh* より小さいので，式(3)の *P* を大きく見積もることになり，*η* は大きめに求まる．", left=0)
item("③　入口付近の流れ：管の入口からしばらくの間は流速分布が放物線になっていない（助走区間）．その区間では式(2)の分布が"
     "成り立たないので，管が短いほど誤差が大きくなる．", left=0)
item("④　温度の変化：5回の測定で水温は 19.0〜19.7 ℃と変化した．流している間にも水温が変わると，粘性率が変わる．", left=0)
item(f"⑤　水の漏れ：実験中，毛細管とビニルチューブのつなぎ目などから水がわずかに漏れていた．漏れた水はビーカーに入らないので，"
     f"流出した水量 *m* は実際に毛細管を流れた量より小さく測られる．式({e3})より *η* は *m* に反比例するので，*η* は大きめに"
     f"求まる．本実験の値が文献値より{(EX1['eta'] - ETA_TH) / ETA_TH * 100:.1f} %大きかったことと向きが一致しており，"
     f"漏れが 1.5 %程度（5分間で約{EX1['mm'] * 1e3 * (EX1['eta'] / ETA_TH - 1):.2f} g）あれば，この差を説明できる．"
     f"また，つなぎ目から空気が入ると毛細管の中に気泡ができて流れをさまたげるので，1回目の水量が少なかった原因の1つにも"
     f"なりうる．漏れを防ぐには，つなぎ目をしっかり差し込み，測定前に漏れがないことを確かめる必要がある．", left=0)
item(f"⑥　層流の条件：流量から平均流速を求めると約{v_mean * 100:.1f} cm/s，レイノルズ数は *Re*＝*ρvd*/*η*≒{RE:.0f} と"
     f"なった．これは乱流になる目安（約 2000）よりはるかに小さいので，Hagen–Poiseuille の法則が前提とする層流の条件は満たされて"
     f"いる．", left=0)
body("また，1回目の水量が少なかったのは，流し始めの気泡や，ピンチコックを開いてから流れが安定するまでの時間差によると考えられる．"
     "1回目を除くと文献値とよく一致したことから，測定を始める前に十分に水を流して，管の中の空気を追い出しておくことが大切である．")

heading("6.2　ベルヌーイの定理について", 2)
heading("(1)　ピトー管による流速と圧力差の関係", 3)
body(f"ピトー管の側面の穴 A（流速 *V*）と先端の穴 B（流速 0）に式({b1})を当てはめると，高さは同じなので")
eq(r"\dfrac{1}{2}\rho V^2+P_A=\dfrac{1}{2}\rho\cdot0^2+P_B\quad\Rightarrow\quad V=\sqrt{\dfrac{2(P_B-P_A)}{\rho}}",
   numbered=False)
body(f"となる．流速は圧力差の平方根に比例する．表{tb1}と図{fb3}の結果では，80 V（{RPM[-1]} rpm）で *V*＝{P_v[-1]:.2f} m/s で"
     f"あった．回転数と流速はおおむね比例しており，羽根が1回転するごとに一定量の空気を送り出していることがわかる．ただし，"
     f"指導書の測定例（3260 rpm で 12.3 m/s）と比べると約{(1 - P_v[-1] / 12.3) * 100:.0f} %小さい．ピトー管の向きが流れと"
     f"平行からずれていると *P*_{{B}} が小さく測られるので，その影響が考えられる．")
heading("(2)　ベンチュリ管による流速・流量と圧力差の関係", 3)
body(f"孔 A（細い所，*S*_{{A}}）と B（太い所，*S*_{{B}}）に式({b1})を当てはめると，高さは同じなので")
eq(r"\dfrac{1}{2}\rho V_A^2+P_A=\dfrac{1}{2}\rho V_B^2+P_B\quad\Rightarrow\quad V_A^2-V_B^2=\dfrac{2(P_B-P_A)}{\rho}",
   numbered=False)
body(f"となる．連続の式({b3})より *V*_{{B}}＝*V*_{{A}}*S*_{{A}}/*S*_{{B}} を代入すると")
eq(r"V_A^2\left\{1-\left(\dfrac{S_A}{S_B}\right)^2\right\}=\dfrac{2(P_B-P_A)}{\rho}\quad\Rightarrow\quad"
   r"V_A=S_B\sqrt{\dfrac{2(P_B-P_A)}{\rho\left(S_B^2-S_A^2\right)}},\qquad V_B=S_A\sqrt{\dfrac{2(P_B-P_A)}{\rho\left(S_B^2-S_A^2\right)}}",
   numbered=False, size=11)
body("が得られる．流量 *Q*＝*S*_{A}*V*_{A}＝*S*_{B}*V*_{B} は")
eq(r"Q=S_AS_B\sqrt{\dfrac{2(P_B-P_A)}{\rho\left(S_B^2-S_A^2\right)}}\ \propto\ \sqrt{P_B-P_A}", numbered=False)
body(f"であり，圧力差の平方根に比例する．本装置では係数は {CQ * 1e3:.3f}×10⁻³ m³/(s·Pa^{{1/2}}) となる．図{fb5}の曲線の形は"
     f"この関係と一致した．")
body(f"一方，ベンチュリ管の太い所の流速 *V*_{{1}} は，80 V で{V1[-1]:.1f} m/s となり，同じ回転数でピトー管で測った流速"
     f"（{P_v[-1]:.2f} m/s）の約{RATIO:.1f}倍であった．風洞の流れはベンチュリ管の太い所の流れと同程度のはずなので，この差は"
     f"大きい．指導書の測定例では *V*_{{1}} はピトー管の流速の約0.6倍である．ベンチュリ管の測定では傾斜倍率を {VT[0]} として"
     f"計算したが，もし倍率が 10 であれば *V*_{{1}} は{V1[-1] * math.sqrt(VT[0] / 10):.1f} m/s となり，ピトー管の結果とほぼ"
     f"一致する．傾斜倍率の記録や読み取りに誤りがあった可能性がある．")
heading("(3)　実験結果についての考察（有効数字とグラフの形）", 3)
body(f"ピトー管の圧力差は，低い回転数では 0.06〜0.6 mmH₂O と非常に小さい．傾斜管の目盛は 0.01 単位で読んでいるので，読み取りの"
     f"誤差 ±0.005 を倍率で割ると ±0.0025 mmH₂O 程度となり，0.06 mmH₂O に対しては約 4 %の誤差になる．流速は圧力差の平方根なので"
     f"誤差は半分になるが，それでも有効数字は2桁程度である．一方，回転数が大きい所では圧力差が大きく，有効数字3桁で流速を"
     f"求められる．回転数－流速のグラフが低回転で直線からずれたのは，この読み取り精度の違いによると考えられる．また，"
     f"回転数は「電圧－回転数」のグラフから読み取った値であり，実際の回転数とずれている可能性がある．")
heading("(4)　ベルヌーイの定理についての考察", 3)
body("(i) ½*ρV*² と *ρgz* が圧力の次元をもつこと：*ρ*［kg/m³］，*V*［m/s］より ½*ρV*² の単位は kg/m³·m²/s²＝kg/(m·s²)．"
     "*ρgz* も kg/m³·m/s²·m＝kg/(m·s²) である．一方，圧力の単位 Pa＝N/m²＝(kg·m/s²)/m²＝kg/(m·s²) であり，3つの項は"
     "すべて同じ次元（単位体積あたりのエネルギー J/m³＝N/m²）をもつ．")
body("(ii) 縮む流体の場合：圧縮性流体では，体積が変わるときに圧力がする仕事（*P dV*）もエネルギーに含める必要がある．単位質量の"
     "流体について，流線に沿ったエネルギー保存を考えると，圧力による仕事の項は ∫*dP*/*ρ* となり")
eq(r"\int\dfrac{dP}{\rho}+\dfrac{1}{2}V^2+gz=\text{一定}", numbered=False)
body("が成り立つ．*ρ* が一定なら ∫*dP*/*ρ*＝*P*/*ρ* となり，両辺に *ρ* を掛けると式(1)に戻る．")
body("(iii) トリチェリーの定理：水面から深さ *H* の位置にある小さな穴から水が流れ出るとき，水面（流速≒0，圧力は大気圧 *P*_{0}，"
     "高さ *H*）と穴（流速 *V*，圧力 *P*_{0}，高さ 0）にベルヌーイの定理を当てはめると")
eq(r"\dfrac{1}{2}\rho\cdot0^2+\rho gH+P_0=\dfrac{1}{2}\rho V^2+0+P_0\quad\Rightarrow\quad V=\sqrt{2gH}", numbered=False)
body("となる．流出する速さは，高さ *H* から物体が自由落下したときの速さと同じであり，これをトリチェリーの定理という．")
body("(iv) マグヌス効果：回転しながら飛ぶボールのまわりでは，ボールの表面が空気を引きずるため，回転の向きと空気の流れが同じ側"
     "では流速が大きく，逆の側では小さくなる．ベルヌーイの定理より，流速が大きい側は圧力が小さく，小さい側は圧力が大きいので，"
     "ボールは圧力の小さい側へ押される．野球のカーブやサッカーのバナナシュートが曲がるのはこのためである．")
heading("(5)　実験器具や定理の応用例", 3)
item("・飛行機のピトー管：機体の先端や翼に取り付けたピトー管で全圧と静圧の差を測り，対気速度を求めている．凍結による詰まりが"
     "事故の原因になったこともあり，ヒーターで温められている．", left=0)
item("・ベンチュリ管・気化器：ガソリンエンジンの気化器（キャブレター）では，ベンチュリ部で流速を上げて圧力を下げ，燃料を"
     "吸い出して霧状にする．水道や工場の配管でも流量計として使われる．", left=0)
item("・霧吹きとアスピレーター：細い管の口を空気が速く流れると圧力が下がり，液体が吸い上げられる．化学実験の水流ポンプ"
     "（アスピレーター）も同じ原理で，水の速い流れで減圧する．", left=0)
item("・飛行機の翼の揚力：翼の上側を流れる空気は速く，下側は遅いため，上下に圧力差が生じて揚力となる（実際には翼が空気を下向き"
     "に曲げる反作用としても説明される）．", left=0)

heading("7．まとめ")
body(f"毛細管を流れる水の量から，Hagen–Poiseuille の法則を用いて水の粘性率を求めた．5回の平均では "
     f"*η*＝({ALL['eta'] * 1e3:.3f}±{ALL['E'] * 1e3:.3f})×10⁻³ kg/(m·s) であったが，流量が明らかに少なかった1回目を除くと "
     f"*η*＝({EX1['eta'] * 1e3:.3f}±{EX1['E'] * 1e3:.3f})×10⁻³ kg/(m·s) となり，文献値との相対誤差は"
     f"{abs(EX1['eta'] - ETA_TH) / ETA_TH * 100:.1f} %であった．")
body(f"風洞ではピトー管とベンチュリ管を用いて流速と流量を測定し，ベルヌーイの定理と連続の式から，流速が圧力差の平方根に比例すること，"
     f"細い所ほど流速が大きくなることを確かめた．80 V での流速はピトー管で{P_v[-1]:.2f} m/s であった．ベンチュリ管の流速は"
     f"ピトー管の約{RATIO:.1f}倍となり，傾斜倍率の記録を含めて検討の余地が残った．")
C.references([
    "[1] 東京理科大学 工学部 電気工学科，“物理学実験 2．液体の粘性率”，2026．",
    "[2] 東京理科大学 工学部 電気工学科，“物理学実験 3．風洞によるベルヌーイの定理”，2026．",
    "[3] 国立天文台 編，“理科年表 2024”，丸善出版，2023．",
])

for t in C.doc.tables:
    for r in t.rows[:-1]:
        for c in r.cells:
            for p in c.paragraphs:
                p.paragraph_format.keep_with_next = True

out = os.path.join(HERE, "液体の粘性率と風洞によるベルヌーイの定理_報告書.docx")
C.save(out)


# ================================================================ Excel（計算式とグラフ）
def workbook(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "粘性率"
    ws.append(["回", "毛細管の長さ [cm]", "h [cm]", "ビーカー前 [g]", "ビーカー後 [g]", "水量 m [g]", "水温 [℃]", "η [kg/(m·s)]"])
    for i in range(5):
        r = i + 2
        ws.append([i + 1, LEN[i], HH[i], B0[i], B1[i], f"=E{r}-D{r}", TW[i],
                   f"=PI()*$K$2^4*$K$3^2*9.8*(C{r}/100)*$K$4/(8*(F{r}/1000)*AVERAGE($B$2:$B$6)/100)"])
    ws["J2"], ws["K2"] = "r [m]", R_CAP
    ws["J3"], ws["K3"] = "ρ [kg/m^3]", RHO_W
    ws["J4"], ws["K4"] = "t [s]", T_FLOW
    ws["J6"], ws["K6"] = "η（5回の平均）", "=PI()*K2^4*K3^2*9.8*(AVERAGE(C2:C6)/100)*K4/(8*(AVERAGE(F2:F6)/1000)*AVERAGE(B2:B6)/100)"
    ws["J7"], ws["K7"] = "η（2〜5回の平均）", "=PI()*K2^4*K3^2*9.8*(AVERAGE(C3:C6)/100)*K4/(8*(AVERAGE(F3:F6)/1000)*AVERAGE(B3:B6)/100)"
    ch = C.base_chart("測定回", "粘性率 η [kg/(m·s)]", h=8)
    s = Series(Reference(ws, min_col=8, min_row=2, max_row=6), Reference(ws, min_col=1, min_row=2, max_row=6), title="η")
    s.marker = C.marker("circle", 7, C.BLUE)
    C.line(s, none=True)
    ch.series.append(s)
    ch.legend = None
    ws.add_chart(ch, "J10")
    p = wb.create_sheet("ピトー管")
    p.append(["電圧 [V]", "回転数 [rpm]", "傾斜倍率", "h0", "h'", "h [mmH2O]", "PB-PA [Pa]", "V [m/s]"])
    for i in range(len(RPM)):
        r = i + 2
        p.append([gV[i], RPM[i], PT[i], P0[i], P1[i], f"=(E{r}-D{r})/C{r}*10", f"=F{r}/1000*1000*9.81",
                  f"=SQRT(2*G{r}/1.23)"])
    ch = C.base_chart("羽根の回転数 [rpm]", "流速 V [m/s]", h=8)
    s = Series(Reference(p, min_col=8, min_row=2, max_row=10), Reference(p, min_col=2, min_row=2, max_row=10), title="V")
    s.marker = C.marker("circle", 7, C.BLUE)
    C.line(s, none=True)
    ch.series.append(s)
    ch.legend = None
    p.add_chart(ch, "J2")
    v = wb.create_sheet("ベンチュリ管")
    v.append(["電圧 [V]", "回転数 [rpm]", "傾斜倍率", "h0", "h'", "h [mmH2O]", "PB-PA [Pa]", "V5 [m/s]", "V1 [m/s]",
              "流量 [m^3/s]"])
    for i in range(len(RPM)):
        r = i + 2
        v.append([gV[i], RPM[i], VT[i], V0[i], V1r[i], f"=(E{r}-D{r})/C{r}*10", f"=F{r}/1000*1000*9.81",
                  f"=$M$2*SQRT(2*G{r}/(1.23*($M$2^2-$M$3^2)))", f"=H{r}*$M$3/$M$2", f"=$M$2*I{r}"])
    v["L2"], v["M2"], v["L3"], v["M3"] = "S1 [m^2]", S1, "S5 [m^2]", S5
    ch = C.base_chart("羽根の回転数 [rpm]", "流速 [m/s]", h=8)
    for k, (cc, name, color) in enumerate(((9, "V1", C.BLUE), (8, "V5", C.ORANGE))):
        s = Series(Reference(v, min_col=cc, min_row=2, max_row=10), Reference(v, min_col=2, min_row=2, max_row=10),
                   title=name)
        s.marker = C.marker(["circle", "square"][k], 7, color)
        C.line(s, none=True)
        ch.series.append(s)
    v.add_chart(ch, "L6")
    for s_ in (ws, p, v):
        for c in s_[1]:
            c.font = Font(bold=True)
    bio = io.BytesIO()
    wb.save(bio)
    open(path, "wb").write(C._patch_xlsx(bio.getvalue()))


workbook(os.path.join(HERE, "液体の粘性率とベルヌーイの定理_データとグラフ.xlsx"))
tmp = os.path.join(HERE, "_pdf")
os.makedirs(tmp, exist_ok=True)
subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmp, out], check=True, capture_output=True)
os.replace(os.path.join(tmp, os.path.basename(out).replace(".docx", ".pdf")), out.replace(".docx", ".pdf"))
os.rmdir(tmp)
print("saved", out)
print("eta", ALL["eta"], ALL["E"], EX1["eta"], EX1["E"], ETA_TH, RE, v_mean)
print("pitot", P_v[-1], kp, R2p, "venturi", V1[-1], V5[-1], R2v, RATIO, CQ)
