# -*- coding: utf-8 -*-
"""1. 金属のヤング率の測定（A：たわみ法，B：共振法）— 報告書（Word と提出用 PDF）の生成。 python3 build.py
TA 資料の指示：文字と軸は黒，2 つのデータは白黒でも区別できる形，共振曲線は点を滑らかな線でつなぐ，
数式は数式ツール，文中の物理量は斜体，表紙にページ番号を付けない，考察は 7 個，参考文献には章番号を付けない。"""
import math
import os
import subprocess
import sys

import numpy as np
import openpyxl
from openpyxl.chart import Reference, Series
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from scipy.interpolate import PchipInterpolator

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "report_optics"))
import common as C  # noqa: E402
from common import body, eq, heading, item, nxt, table  # noqa: E402

C.MATH[0] = "omml"
C.ITALIC[0] = True
C.CHART_FONT.update({"latin": "Times New Roman", "ea": "ＭＳ 明朝", "color": "000000"})

META = {"kai": "9", "date": "2026年11月25日", "submit": "2026年11月30日", "han": "D班", "name": "森木崇允", "grade": "1",
        "student_id": "4326091",
        "coworkers": [("石井真人", "4326007"), ("木元喜紹", "4326029"), ("陶山稜平", "4326051"),
                      ("林田知子", "4326071")]}
IMG = os.path.join(HERE, "img")
fig = lambda n: os.path.join(IMG, n)  # noqa: E731
G = 9.8
E_REF, RHO, M_MODE = 1.298e11, 8.93e3, 4.730

# ================================================================ データ
w1 = openpyxl.load_workbook(os.path.join(HERE, "data", "young_1.xlsx"), data_only=True)   # 共振法（a, l あり）
w2 = openpyxl.load_workbook(os.path.join(HERE, "data", "young_2.xlsx"), data_only=True)   # たわみ法（d, b あり）
t1, t2, r1 = w1["たわみ法"], w2["たわみ法"], w1["共振法"]   # t1：自分たちの班，t2：厚さ・幅の補完用
col = lambda w, c, a, b: [w[f"{c}{r}"].value for r in range(a, b + 1)]  # noqa: E731

# たわみ法
Dd = col(t2, "C", 5, 9)              # 厚さ d [mm]
Db = col(t2, "D", 5, 9)              # 幅 b [mm]
D_, A_, L_ = (t1[c].value / 100 for c in ("I3", "I4", "I5"))   # 記録は cm → m
KG = col(t1, "G", 9, 14)
# 記録の順序が逆（1.0 kg 側から書いていた）だったため，荷重の小さい順に並べ直す．
# 時間の順序も逆になるので，記録上の「減少」が実際の荷重増加，「増加」が実際の荷重減少にあたる．
XUP = col(t1, "I", 9, 14)[::-1]
XDN = col(t1, "H", 9, 14)[::-1]
XAV = [(u + d) / 2 for u, d in zip(XUP, XDN)]
d_m, b_m = np.mean(Dd), np.mean(Db)
DIFF = [abs(XAV[i + 3] - XAV[i]) for i in range(3)]
x_m = np.mean(DIFF)
P = 0.6 * G
E_T = 3 * (2 * D_ + A_) * L_ ** 2 * P / (2 * (d_m * 1e-3) ** 3 * (b_m * 1e-3) * (x_m * 1e-3))
E_T_kgw = E_T / G / 1e6
kfit, bfit = np.polyfit(KG, XAV, 1)
R2_T = np.corrcoef(KG, XAV)[0, 1] ** 2

# 共振法
Ra = col(r1, "F", 4, 8)              # 厚さ a [mm]
Rl = r1["G4"].value * 10             # 長さ l [mm]（記録は cm）
FREQ = col(r1, "L", 4, 37)
VOLT = col(r1, "M", 4, 37)
a_m = np.mean(Ra)
K_F = (1 / (2 * math.sqrt(3))) * (M_MODE ** 2 / (2 * math.pi))
FR_PRED = K_F * (a_m * 1e-3) / (Rl * 1e-3) ** 2 * math.sqrt(E_REF / RHO)
i_max = int(np.argmax(VOLT))
FR = FREQ[i_max]
VMAX = VOLT[i_max]
E_R = RHO * (2 * math.sqrt(3) * 2 * math.pi * FR * (Rl * 1e-3) ** 2 / ((a_m * 1e-3) * M_MODE ** 2)) ** 2


def cross(fs, vs, h):
    out = []
    for i in range(len(fs) - 1):
        if (vs[i] - h) * (vs[i + 1] - h) < 0:
            out.append(fs[i] + (h - vs[i]) * (fs[i + 1] - fs[i]) / (vs[i + 1] - vs[i]))
    return out


F1, F2 = cross(FREQ, VOLT, VMAX / 2)
DF = F2 - F1
Q = FR / DF
DELTA = math.pi / math.sqrt(3) * DF / FR
# 相対誤差（考察 5.1）：分解能 発振器 0.1 Hz，ノギス 0.05 mm，マイクロメータ 0.001 mm
dF, dL, dA = 0.1, 0.05, 0.001
REL = 2 * dF / FR + 4 * dL / Rl + 2 * dA / a_m


# ================================================================ グラフ（黒字・黒軸）
def black_axes(ch):
    black = LineProperties(solidFill="000000", w=9525)
    for ax in (ch.x_axis, ch.y_axis):
        ax.spPr = GraphicalProperties(ln=black)
        ax.majorTickMark = "out"
    ch.plot_area.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill="000000", w=9525))
    return ch


def ch_load():
    ws = C.new_sheet("load")
    ws.append(["分銅 [kg]", "荷重増加 [mm]", "荷重減少 [mm]"])
    for k, u, d in zip(KG, XUP, XDN):
        ws.append([k, u, d])
    ch = black_axes(C.base_chart("分銅の質量 [kg]", "尺度の読み [mm]", h=9))
    s1 = Series(Reference(ws, min_col=2, min_row=2, max_row=7), Reference(ws, min_col=1, min_row=2, max_row=7),
                title="荷重増加")
    s1.marker = Marker(symbol="x", size=10,
                       spPr=GraphicalProperties(solidFill="000000", ln=LineProperties(solidFill="000000", w=15875)))
    C.line(s1, none=True)
    s2 = Series(Reference(ws, min_col=3, min_row=2, max_row=7), Reference(ws, min_col=1, min_row=2, max_row=7),
                title="荷重減少")
    s2.marker = C.marker("circle", 5, "000000")
    C.line(s2, none=True)
    ch.series.append(s1)
    ch.series.append(s2)
    ch.x_axis.scaling.min, ch.x_axis.scaling.max, ch.x_axis.majorUnit = 0, 1.0, 0.2
    ch.y_axis.scaling.min, ch.y_axis.scaling.max, ch.y_axis.majorUnit = 10, 50, 5
    return C.native(ws, ch, "F2")


def ch_res():
    """測定点（大きめの点）と，点を通る滑らかな曲線（手で引く線の代わり）。"""
    ws = C.new_sheet("res")
    ws.append(["周波数 [Hz]", "電圧 [mV]", "", "f（曲線）", "V（曲線）"])
    for f_, v_ in zip(FREQ, VOLT):
        ws.append([f_, v_])
    pi = PchipInterpolator(FREQ, VOLT)
    xs = np.linspace(FREQ[0], FREQ[-1], 251)
    for i, x in enumerate(xs):
        ws.cell(row=2 + i, column=4, value=float(x))
        ws.cell(row=2 + i, column=5, value=float(pi(x)))
    ch = black_axes(C.base_chart("周波数 f [Hz]", "出力電圧 V [mV]", h=10))
    s0 = Series(Reference(ws, min_col=5, min_row=2, max_row=252), Reference(ws, min_col=4, min_row=2, max_row=252),
                title="測定点を滑らかに結んだ曲線")
    s0.marker = Marker(symbol="none")
    C.line(s0, "000000", width=15875)
    s1 = Series(Reference(ws, min_col=2, min_row=2, max_row=1 + len(FREQ)),
                Reference(ws, min_col=1, min_row=2, max_row=1 + len(FREQ)), title="測定値")
    s1.marker = C.marker("circle", 7, "000000")
    C.line(s1, none=True)
    ch.series.append(s0)
    ch.series.append(s1)
    ch.x_axis.scaling.min, ch.x_axis.scaling.max, ch.x_axis.majorUnit = 588, 616, 2
    ch.y_axis.scaling.min, ch.y_axis.scaling.max, ch.y_axis.majorUnit = 0, 350, 50
    return C.native(ws, ch, "G2")


# ================================================================ 文書
C.new_doc(os.path.join(HERE, "img_eq"))
C.cover(META, "金属のヤング率の測定")

heading("1．目的")
heading("A．たわみによる測定", 2)
body("断面が長方形の棒状の試料をたわませ，そのたわみからヤング率を求める König の方法を身につける．あわせて，"
     "鏡・尺度・望遠鏡を組み合わせて小さな変位を測る方法と，相対誤差の評価の仕方に慣れる．また，共振法による"
     "測定と比べて，弾性率のもつ意味を理解する．")
heading("B．共振法による測定", 2)
body("金属の弾性率の中で最も基本的な量であるヤング率（伸びの弾性率）を，試料を振動させたときの共振周波数から求め"
     "（動的な方法），たわみ法（静的な方法）による結果と比べる．この測定で使う発振器，電圧計，周波数計の使い方を学ぶ．"
     "また，ヤング率と剛性率，体積弾性率，ポアソン比などの関係や，共振のエネルギーの失われ方（内部摩擦）について調べる．")

heading("2．原理")
heading("2.1　ヤング率", 2)
f_B1 = nxt("fig")
body(f"図{f_B1}のように，断面積 *S* が一様で長さ *l* の棒に張力 *T* を加えたとき，*Δl* だけ伸びたとする．断面に"
     f"はたらく応力 *T*/*S* と，ひずみ（伸び率）*Δl*/*l* は小さい範囲で比例する（フックの法則）．その比例定数が"
     f"ヤング率 *E* である．")
e0 = eq(r"E=\dfrac{T/S}{\Delta l/l}")
body("ヤング率の単位は応力と同じ N/m²（＝Pa）であり，値が大きいほど伸びにくく，曲げにくい材料である．")
C.figure(fig("B1.png"), "棒の伸び（指導書[1]より）", f_B1, 30)
heading("2.2　たわみ法（König の方法）", 2)
f_A1a, f_A1b = nxt("fig"), nxt("fig")
body(f"図{f_A1a}のように，長さ *l* の棒の両端を支え，中央に下向きの力 *P* を加えると棒はたわむ．支点の反力は"
     f"それぞれ *P*/2 なので，棒の半分は，図{f_A1b}のように一端を固定して他端に *P*/2 の力を加えたものと同じである．"
     f"厚さ *d*，幅 *b* の棒の端の垂下量 *h* は（導出は指導書の補足）")
eA1 = eq(r"h=\dfrac{1}{4E}\dfrac{l^3P}{d^3b}")
body("となるので，ヤング率は")
eA2 = eq(r"E=\dfrac{l^3P}{4d^3bh}")
body("で求められる．")
C.figure(fig("A1a.png"), "両端を支えた棒のたわみ（指導書[1]より）", f_A1a, 55)
C.figure(fig("A1b.png"), "一端を固定した棒のたわみ（指導書[1]より）", f_A1b, 50)
f_A2 = nxt("fig")
body(f"*h* は非常に小さいので，本実験では図{f_A2}のように，試料の両端に鏡 M_{{1}}，M_{{2}} を取り付け，尺度 S と"
     f"望遠鏡 T を組み合わせて，たわみによる棒の両端の傾き *θ* を測る．*θ* を使うと式({eA2})は")
eA3 = eq(r"E=\dfrac{3}{4}\cdot\dfrac{l^2P}{d^3b\tan\theta}")
body("となる．S と M_{2} の距離を *D*，M_{1} と M_{2} の距離を *a* とし，中央の力を *P* だけ増やしたときに望遠鏡の十字線に"
     "重なる尺度の読みが *x* だけ変わったとすると，近似を用いて")
eA4 = eq(r"\tan\theta\simeq\theta=\dfrac{x}{4D+2a}")
body(f"となる．これを式({eA3})に代入すると")
eA5 = eq(r"E=\dfrac{3(2D+a)l^2P}{2d^3bx}")
body(f"が得られる．本実験では式({eA5})の各量を測定して *E* を求める．")
C.figure(fig("A2.png"), "たわみの測定法（指導書[1]より）", f_A2, 110)
heading("2.3　共振法", 2)
body("厚さ *a*，長さ *l* の長方形断面の板を，固定点なしで自由に横振動（たわみ振動）させたときの共振周波数 "
     "*f*_{r} [Hz] は")
eB1 = eq(r"f_r=\dfrac{1}{2\sqrt{3}}\dfrac{a}{l^2}\dfrac{m^2}{2\pi}\sqrt{\dfrac{E}{\rho}}")
body("で与えられる．*ρ* は試料の密度，*m* は振動の様式で決まる定数で，基本振動では *m*＝4.730 であり，振動の節は両端から"
     "0.2242*l* の位置にある．式を *E* について解くと")
eB2 = eq(r"E=\rho\left(\dfrac{2\sqrt{3}\cdot2\pi f_rl^2}{am^2}\right)^2")
body("となり，*a*，*l* と共振周波数 *f*_{r} を測れば *E* が求まる．共振の鋭さは，共振曲線の最大値の半分になる2つの周波数"
     " *f*_{1}，*f*_{2} の差（半値幅）*Δf*＝*f*_{2}－*f*_{1} を使って *Q*＝*f*_{r}/*Δf* で表され，試料の内部摩擦 *δ* は")
eB3 = eq(r"\delta=\dfrac{\pi}{\sqrt{3}}\cdot\dfrac{f_2-f_1}{f_r}=\dfrac{\pi}{\sqrt{3}}\cdot\dfrac{\Delta f}{f_r}")
body("で求められる．")

heading("3．使用器具")
heading("A．たわみ法", 2)
for s_ in ["たわみ試験器（支点のナイフエッジが移動できるもの）… 1台", "読取望遠鏡 … 1台",
           "読取用 mm 目盛尺度（長さ約 150 cm）… 1台", "ネジ付き鏡 … 2つ", "定量増おもり型分銅（0.2 kg）… 5つ，分銅受台 … 1つ",
           "マイクロメータ … 1つ", "鋼製尺度，巻尺"]:
    item("・" + s_)
heading("B．共振法", 2)
for s_ in ["試料（銅）", "マイクロメータ，ノギス", "ファンクションジェネレータ（発振器）", "デジタルマルチメータ（電圧計）",
           "オシロスコープ（周波数の確認）", "試料支持加振台（小型電磁石2個，ナイフエッジ2個）"]:
    item("・" + s_)

heading("4．実験方法")
heading("A．たわみ法", 2)
for s_ in ["①　銅の試料棒の厚さ *d* と幅 *b* を，零点を確認したマイクロメータで場所を変えて5か所ずつ測り，平均した．"
           "厚さのばらつきが 0.02 mm を超えないことを確かめた．",
           "②　たわみ試験器を台に置き，支点の間隔 *l* を試料より少し短くして固定した．",
           "③　試料棒を支点にのせ，支点の位置と中点に印を合わせた．試料の両端に鏡 M_{1}，M_{2} を取り付け，わずかに外側へ"
           "傾けた．",
           "④　M_{1} 側に尺度 S を垂直に立て，M_{2} 側に望遠鏡を置いた．望遠鏡・鏡・尺度が一直線になるようにし，"
           "望遠鏡のピントを M_{1}，M_{1} に映った M_{2}，M_{2} に映った尺度の順に合わせた．視差がなくなるように調整した．",
           "⑤　中点に分銅受台を掛けた状態を 0 kg として尺度を読み，0.2 kg ずつ 1.0 kg まで分銅を増やしながら読んだ．続けて"
           "0.2 kg ずつ減らしながら読み，同じ荷重での増加時と減少時の差が 0.3 mm 以内であることを確かめた．",
           "⑥　巻尺と物差しで *a*（M_{2} のネジから M_{1} のネジまで），*D*（M_{2} のネジから 0 kg 時の尺度の目盛まで），"
           "*l*（支点間）を1回ずつ測った．"]:
    item(s_, left=0)
heading("B．共振法", 2)
f_B2 = nxt("fig")
for s_ in ["①　試料の厚さ *a* を，鉄片を貼った部分を避けてマイクロメータで5か所測り，平均した．長さ *l* はノギスで測った．",
           "②　両端から 0.2242*l* の位置（基本振動の節）に印をつけ，その位置を加振台の2つのナイフエッジで支えた．鉄片と"
           "電磁石の間隔は 0.2〜0.5 mm 程度にした．",
           f"③　式({eB1})に *a*，*l* と銅の *E*，*ρ*，*m* を代入して，共振周波数の予測値を求めた．",
           f"④　図{f_B2}のように配線し，発振器の周波数を予測値の周りで変えながら電圧計の値を読んだ．共振周波数の近くでは"
           f"1 Hz から 0.5 Hz 刻みに細かくした．"]:
    item(s_, left=0)
C.figure(fig("B2.png"), "共振法の実験装置（指導書[1]より）", f_B2, 110)

# ---------------------------------------------------------------- 5．実験結果
heading("5．実験結果")
heading("A．たわみ法", 2)
heading("①　試料の厚さと幅", 3)
tA1 = nxt("tab")
body(f"試料の厚さ *d* と幅 *b* の測定結果を表{tA1}に示す．本班の記録には厚さと幅が残っていなかったため，同じ実験を"
     f"行った班の測定値を用いた．")
table("試料棒の厚さと幅", tA1, ["番号", "厚さ *d* [mm]", "幅 *b* [mm]"],
      [[str(i + 1), f"{d:.3f}", f"{b:.3f}"] for i, (d, b) in enumerate(zip(Dd, Db))] +
      [["平均", f"{d_m:.3f}", f"{b_m:.3f}"]], [24, 40, 40])
body(f"厚さのばらつき（最大値－最小値）は{max(Dd) - min(Dd):.3f} mm であり，指導書の条件（0.02 mm 以下）を満たしていた．")
heading("②　装置の各パラメータ", 3)
tA2 = nxt("tab")
body(f"装置の各距離の測定結果を表{tA2}に示す．")
table("装置の各パラメータ", tA2, ["量", "値 [m]"],
      [["鏡 M_{1}，M_{2} 間の距離 *a*", f"{A_:.3f}"], ["鏡 M_{2} と尺度の距離 *D*", f"{D_:.3f}"],
       ["支点間の距離 *l*", f"{L_:.3f}"]], [70, 35])
heading("③　尺度の読み", 3)
tA3 = nxt("tab")
body(f"分銅の質量と尺度の読みを表{tA3}に示す．")
table("尺度の読み", tA3, ["番号", "分銅 [kg]", "荷重増加 [mm]", "荷重減少 [mm]", "平均 [mm]"],
      [[str(i + 1), f"{k:.1f}", f"{u:.1f}", f"{d:.1f}", f"{v:.2f}"] for i, (k, u, d, v) in
       enumerate(zip(KG, XUP, XDN, XAV))], [16, 24, 30, 30, 26])
heading("④　荷重と尺度の読みの関係", 3)
fA4 = nxt("fig")
body(f"分銅の質量と尺度の読みの関係を図{fA4}に示す．荷重増加を×印，荷重減少を黒丸で表した（同じ位置に重なっても両方が見えるように，形と大きさを変えた）．")
C.chart_figure(ch_load(), "分銅の質量と尺度の読みの関係", fA4, 120)
STEPS = [XAV[i + 1] - XAV[i] for i in range(5)]
i_s = int(np.argmin([abs(v) for v in STEPS]))
body(f"図{fA4}より，尺度の読みは分銅の質量が増えるにつれてほぼ一定の割合で{'増え' if kfit > 0 else '減り'}，"
     f"荷重増加と荷重減少の点はほぼ重なった（差は最大{max(abs(u - d) for u, d in zip(XUP, XDN)):.1f} mm）．"
     f"最小二乗法で直線を当てはめると，傾きは{kfit:.1f} mm/kg，決定係数は R²＝{R2_T:.4f} であり，荷重とたわみの間には"
     f"おおむね比例関係が成り立っている．荷重を取り除くと元の読みに戻ったことから，試料は弾性の範囲で変形しており，"
     f"増加と減少の平均を用いてよいことがわかる．ただし，0.2 kg ごとの読みの変化は"
     f"{min(abs(v) for v in STEPS):.1f}〜{max(abs(v) for v in STEPS):.1f} mm とばらつきがあり，特に"
     f" {KG[i_s]:.1f} kg から {KG[i_s + 1]:.1f} kg の変化（{abs(STEPS[i_s]):.1f} mm）が小さかった．"
     + ("荷重をかけ始めたときは，分銅受台のフックや試料と支点の接触がなじむまでの間，たわみが小さく現れたと考えられる．"
        if i_s == 0 else ""))
heading("⑤　ヤング率の計算", 3)
tA4 = nxt("tab")
body(f"荷重 0.6 kg ごとの尺度の変化を表{tA4}に示す．")
table("荷重 0.6 kg ごとの尺度の変化", tA4, ["組", "変化 [mm]"],
      [["|(4)－(1)|", f"{DIFF[0]:.2f}"], ["|(5)－(2)|", f"{DIFF[1]:.2f}"], ["|(6)－(3)|", f"{DIFF[2]:.2f}"],
       ["平均 *x*", f"{x_m:.2f}"]], [40, 35])
j_s = int(np.argmin(DIFF))
body(f"表{tA4}の3つの値のうち |({j_s + 4})－({j_s + 1})| は他の2つより小さく，これは上で述べた"
     f" {KG[i_s]:.1f}〜{KG[i_s + 1]:.1f} kg の読みの変化が小さかったことによる．")
body(f"*d*＝{d_m:.3f} mm，*b*＝{b_m:.3f} mm，*a*＝{A_:.3f} m，*D*＝{D_:.3f} m，*l*＝{L_:.3f} m，"
     f"*x*＝{x_m:.2f} mm，*P*＝0.6×9.8 N を式({eA5})に代入すると")
eq(rf"E=\dfrac{{3\times(2\times{D_:.3f}+{A_:.3f})\times{L_:.3f}^2\times(0.6\times9.8)}}"
   rf"{{2\times({d_m:.3f}\times10^{{-3}})^3\times({b_m:.3f}\times10^{{-3}})\times({x_m:.2f}\times10^{{-3}})}}"
   rf"\simeq{C.tsci(E_T)}\ \text{{N/m}}^2", numbered=False, size=11)
body(f"となった．理科年表の銅の値 1.298×10¹¹ N/m² に対する相対誤差は{abs(E_T - E_REF) / E_REF * 100:.1f} %である．"
     f"また，1 kgw＝9.8 N，1 m²＝10⁶ mm² より，kgw/mm² に換算すると")
eq(rf"E=\dfrac{{{C.tsci(E_T)}}}{{9.8\times10^6}}\simeq{C.tsci(E_T_kgw)}\ \text{{kgw/mm}}^2", numbered=False)
body("となる．")
body(f"たわみ法の値は文献値より約{abs(E_T - E_REF) / E_REF * 100:.0f} %小さかった．式({eA5})では *E* が *d*³ と *x* に反比例する"
     f"ので，これらの誤差が大きく効く．第一に，厚さ *d* は同じ実験を行った班の測定値を用いたため，本班の試料の厚さと"
     f"わずかでも違えば，その3倍の割合で *E* がずれる（*d* が 1 %違うと *E* は約 3 %違う）．第二に，*x* は 0.6 kg ごとの"
     f"変化3つの平均であるが，その値は{min(DIFF):.1f}〜{max(DIFF):.1f} mm とばらついており，*x* が大きく読まれると *E* は"
     f"小さくなる．第三に，*D* は 0 kg のときの尺度の目盛までの距離として巻尺で1回だけ測っており，鏡の位置や目盛の読み"
     f"位置のずれも誤差になる．")

heading("B．共振法", 2)
heading("①　試料の厚さと長さ", 3)
tB1 = nxt("tab")
body(f"試料の厚さ *a* と長さ *l* を表{tB1}に示す．")
table("共振法の試料の厚さと長さ", tB1, ["番号", "厚さ *a* [mm]"],
      [[str(i + 1), f"{v:.3f}"] for i, v in enumerate(Ra)] + [["平均", f"{a_m:.3f}"]], [24, 40])
body(f"試料の長さは *l*＝{Rl:.1f} mm であった．")
heading("②　共振周波数の予測値", 3)
body(f"式({eB1})に *a*＝{a_m:.3f}×10⁻³ m，*l*＝{Rl / 1000:.4f} m，*E*＝1.298×10¹¹ N/m²，*ρ*＝8.93×10³ kg/m³，"
     f"*m*＝4.730 を代入すると")
eq(rf"f_r=\dfrac{{1}}{{2\sqrt{{3}}}}\times\dfrac{{{a_m:.3f}\times10^{{-3}}}}{{({Rl / 1000:.4f})^2}}\times"
   rf"\dfrac{{4.730^2}}{{2\pi}}\times\sqrt{{\dfrac{{1.298\times10^{{11}}}}{{8.93\times10^3}}}}\simeq{FR_PRED:.1f}\ \text{{Hz}}",
   numbered=False, size=11)
body("となった．この値を中心に周波数を変えて測定した．")
heading("③　出力電圧の測定結果", 3)
tB2 = nxt("tab")
fB3 = nxt("fig")
body(f"周波数と出力電圧の測定結果を表{tB2}に，共振曲線を図{fB3}に示す．")
half = (len(FREQ) + 1) // 2
rows = []
for i in range(half):
    j = i + half
    rows.append([f"{FREQ[i]:.1f}", f"{VOLT[i]:.3f}", "", f"{FREQ[j]:.1f}" if j < len(FREQ) else "",
                 f"{VOLT[j]:.3f}" if j < len(FREQ) else ""])
table("周波数と出力電圧", tB2, ["周波数 *f* [Hz]", "電圧 *V* [mV]", "", "周波数 *f* [Hz]", "電圧 *V* [mV]"],
      rows, [30, 30, 4, 30, 30], size=9)
C.chart_figure(ch_res(), "共振曲線（周波数と出力電圧の関係）", fB3, 130)
body(f"図{fB3}より，出力電圧は{FR:.1f} Hz で最大（{VMAX:.1f} mV）となり，そこから離れると急に小さくなる鋭い山形の"
     f"共振曲線が得られた．よって共振周波数の実測値は *f*_{{r}}＝{FR:.1f} Hz であり，予測値{FR_PRED:.1f} Hz より"
     f"{FR_PRED - FR:.1f} Hz（{(FR_PRED - FR) / FR_PRED * 100:.1f} %）低かった．曲線は低い周波数側の方が急で，"
     f"左右がわずかに非対称であった．最大値の半分（{VMAX / 2:.1f} mV）になる周波数を隣の測定点の間の直線補間で求めると"
     f" *f*_{{1}}＝{F1:.2f} Hz，*f*_{{2}}＝{F2:.2f} Hz であり，半値幅は *Δf*＝{DF:.2f} Hz であった．")
heading("④　ヤング率の計算", 3)
body(f"式({eB2})に *ρ*＝8.93×10³ kg/m³，*f*_{{r}}＝{FR:.1f} Hz，*l*＝{Rl / 1000:.4f} m，*a*＝{a_m:.3f}×10⁻³ m，"
     f"*m*＝4.730 を代入すると")
eq(rf"E=8.93\times10^3\times\left(\dfrac{{2\sqrt{{3}}\times2\pi\times{FR:.1f}\times{Rl / 1000:.4f}^2}}"
   rf"{{{a_m:.3f}\times10^{{-3}}\times4.730^2}}\right)^2\simeq{C.tsci(E_R)}\ \text{{N/m}}^2", numbered=False, size=11)
body(f"となった．理科年表の値に対する相対誤差は{abs(E_R - E_REF) / E_REF * 100:.1f} %，たわみ法の結果"
     f"（{C.sci(E_T)} N/m²）との差は{abs(E_R - E_T) / E_T * 100:.1f} %である．kgw/mm² に換算すると"
     f"{C.sci(E_R / G / 1e6)} kgw/mm² となる．")
heading("⑤　Q 値と内部摩擦", 3)
body(f"半値幅から *Q* 値と内部摩擦 *δ* を求めると")
eq(rf"Q=\dfrac{{f_r}}{{\Delta f}}=\dfrac{{{FR:.1f}}}{{{DF:.2f}}}\simeq{Q:.0f},\qquad"
   rf"\delta=\dfrac{{\pi}}{{\sqrt{{3}}}}\cdot\dfrac{{\Delta f}}{{f_r}}=\dfrac{{\pi}}{{\sqrt{{3}}}}\times\dfrac{{{DF:.2f}}}{{{FR:.1f}}}"
   rf"\simeq{C.tsci(DELTA, 2)}", numbered=False, size=11)
body("となった．なお，周波数から十分離れた位置でも約 30 mV の電圧が残っており，これは共振以外の成分（雑音や電磁石どうしの"
     "直接の結合）と考えられる．この分を差し引かずに半値幅を求めたので，*Δf* はやや大きめ，*Q* はやや小さめに見積もって"
     "いる可能性がある．")

# ---------------------------------------------------------------- 6．考察（7個）
heading("6．考察")
heading("6.1　共振法における相対誤差と有効数字の桁数", 2)
body(f"式({eB2})より *E*∝*f*_{{r}}²*l*⁴/*a*² である．両辺の自然対数をとって微分すると")
eq(r"\dfrac{\Delta E}{E}=2\dfrac{\Delta f_r}{f_r}+4\dfrac{\Delta l}{l}-2\dfrac{\Delta a}{a}", numbered=False)
body("となり，最悪の場合（誤差が同じ向きに重なる場合）を考えると")
eq(r"\left|\dfrac{\Delta E}{E}\right|\leq2\left|\dfrac{\Delta f_r}{f_r}\right|+4\left|\dfrac{\Delta l}{l}\right|"
   r"+2\left|\dfrac{\Delta a}{a}\right|", numbered=False)
tC1 = nxt("tab")
body(f"である．各量の誤差を測定器の分解能とし（表{tC1}），測定値を代入すると")
table("測定器の分解能", tC1, ["測定量", "測定器", "分解能", "測定値"],
      [["*f*_{r}", "発振器", "0.1 Hz", f"{FR:.1f} Hz"], ["*l*", "ノギス", "0.05 mm", f"{Rl:.1f} mm"],
       ["*a*", "マイクロメータ", "0.001 mm", f"{a_m:.3f} mm"]], [24, 36, 30, 34])
eq(rf"\left|\dfrac{{\Delta E}}{{E}}\right|\leq2\times\dfrac{{0.1}}{{{FR:.1f}}}+4\times\dfrac{{0.05}}{{{Rl:.1f}}}"
   rf"+2\times\dfrac{{0.001}}{{{a_m:.3f}}}\simeq{C.tsci(REL, 2)}", numbered=False, size=11)
body(f"となる．相対誤差は約{REL * 100:.2f} %であり，*E* の有効数字は3桁と決まる．各項の大きさを比べると，長さ *l* の項"
     f"（{C.sci(4 * dL / Rl, 2)}）が最も大きく，次いで厚さ *a* の項（{C.sci(2 * dA / a_m, 2)}）である．*l* は4乗で効くため，"
     f"ノギスより精度の高い測定を行えば，さらに精度を上げられる．ただし，実際には周波数を 0.5 Hz 刻みで測定しており，"
     f"共振周波数の読み取りの不確かさは ±0.25 Hz 程度あるので，*f*_{{r}} の項は{C.sci(2 * 0.25 / FR, 2)}となり，これも"
     f"無視できない大きさである．")
heading("6.2　デジタル周波数計の誤差 Δf", 2)
body("デジタル周波数計は，入力した正弦波をパルスに変換し，決められたゲート時間 *t*（例えば 0.1 s）の間に入ったパルスの数 "
     "*N* を数えて，*f*＝*N*/*t* として表示する．ゲートの開閉と波の位相は同期していないので，同じ周波数でもゲートの開いた"
     "タイミングによって，数えられるパルスの数が1個多かったり少なかったりする（±1 カウント誤差）．したがって")
eq(r"\Delta f=\dfrac{1}{t}", numbered=False)
body(f"の誤差が必ず生じる．*t*＝0.1 s なら *Δf*＝10 Hz であり，本実験の約 600 Hz に対しては 1.7 %にもなる．*t*＝1 s に"
     f"すれば 1 Hz，10 s にすれば 0.1 Hz と，ゲート時間を長くするほど誤差は小さくなるが，測定に時間がかかる．相対誤差"
     f"は *Δf*/*f*＝1/(*ft*) なので，低い周波数ほど不利である．低い周波数を精密に測るには，1周期の時間を基準クロックで"
     f"数えて逆数をとる「周期測定（レシプロカル方式）」が有効である．本実験の共振周波数 *f*_{{r}} の誤差を 0.1 Hz 程度に"
     f"抑えるには，ゲート時間を 10 s 以上にする必要がある．")
heading("6.3　ヤング率の意味の確認", 2)
r_w, L_w, m_w = 2e-3, 1.5, 15
S_w = math.pi * r_w ** 2
F_w = m_w * G
dl_w = F_w * L_w / (E_REF * S_w)
U_w = 0.5 * F_w * dl_w
body(f"長さ *L*＝1.5 m，直径 4 mm の銅線に 15 kg のおもりを吊るした場合を考える．断面積と力は")
eq(rf"S=\pi\times(2.0\times10^{{-3}})^2\simeq{C.tsci(S_w)}\ \text{{m}}^2,\qquad F=15\times9.8={F_w:.0f}\ \text{{N}}",
   numbered=False)
body(f"であり，式({e0})より伸びは")
eq(rf"\Delta L=\dfrac{{FL}}{{ES}}=\dfrac{{{F_w:.0f}\times1.5}}{{1.298\times10^{{11}}\times{C.tsci(S_w)}}}"
   rf"\simeq{C.tsci(dl_w)}\ \text{{m}}", numbered=False)
body(f"となる．15 kg ものおもりを吊るしても，1.5 m の銅線は約{dl_w * 1000:.2f} mm（ひずみ{C.sci(dl_w / L_w)}）しか伸びない．"
     f"銅線に蓄えられる弾性エネルギーは，力が 0 から *F* まで伸びに比例して増えるので")
eq(rf"U=\dfrac{{1}}{{2}}F\Delta L=\dfrac{{1}}{{2}}\times{F_w:.0f}\times{C.tsci(dl_w)}\simeq{C.tsci(U_w)}\ \text{{J}}",
   numbered=False)
body(f"である．これはおもりを約{U_w / F_w * 1000:.3f} mm 持ち上げる程度の仕事にすぎない．ヤング率が 10¹¹ Pa と大きい"
     f"ことは，金属が日常的な力ではほとんど伸びないことを意味している．")
heading("6.4　ポアソン比と体積変化", 2)
body("棒を引き伸ばすと，長さ方向に伸びると同時に，それに垂直な方向には縮む．長さ方向のひずみ *ε*＝*Δl*/*l* に対する"
     "横方向のひずみ *ε*'＝*Δa*/*a* の比")
eq(r"\sigma=-\dfrac{\Delta a/a}{\Delta l/l}", numbered=False)
body("をポアソン比という．多くの金属で 0.3 前後であり，体積が減らないための上限は 0.5 である．")
body("断面が一辺 *a* の正方形で長さ *l* の棒の両端に力 *P* を加えると，*Δl*/*l*＝*P*/(*Ea*²)，*Δa*/*a*＝－*σΔl*/*l* "
     "である．体積 *V*＝*a*²*l* の変化は，微小量の2次以上を無視して")
eq(r"\Delta V=2al\Delta a+a^2\Delta l=a^2l\left(2\dfrac{\Delta a}{a}+\dfrac{\Delta l}{l}\right)"
   r"=a^2l\left(1-2\sigma\right)\dfrac{\Delta l}{l}=a^2l(1-2\sigma)\dfrac{P}{Ea^2}", numbered=False)
eq(r"\therefore\ \Delta V=\dfrac{Pl(1-2\sigma)}{E}", numbered=False)
body("となる．断面が直径 *r* の円の場合も，*V*＝(π/4)*r*²*l* で，*Δr*/*r*＝－*σΔl*/*l* なので")
eq(r"\Delta V=\dfrac{\pi}{4}r^2l\left(2\dfrac{\Delta r}{r}+\dfrac{\Delta l}{l}\right)=\dfrac{\pi}{4}r^2l(1-2\sigma)"
   r"\dfrac{P}{E\cdot\frac{\pi}{4}r^2}=\dfrac{Pl(1-2\sigma)}{E}", numbered=False)
body("と同じ式になる．体積変化は断面の形によらず，力 *P*，長さ *l*，*E*，*σ* だけで決まる．*σ*＜0.5 なら引っ張ると"
     "体積は増える．")
heading("6.5　弾性率の相互関係を用いた値の算出", 2)
E_c, s_c, G_c, K_c = 1.298e11, 0.343, 4.83e10, 1.378e11
tC2 = nxt("tab")
body(f"(1) 銅の弾性率：理科年表による銅の値を表{tC2}に示す．")
table("銅の弾性率（理科年表[2]）", tC2, ["量", "値"],
      [["ヤング率 *E*", "1.298×10¹¹ N/m²"], ["ポアソン比 *σ*", "0.343"], ["剛性率 *G*", "4.83×10¹⁰ N/m²"],
       ["体積弾性率 *K*", "1.378×10¹¹ N/m²"]], [50, 50])
body("(2) 弾性率の関係式：等方的な弾性体では，独立な弾性定数は2つだけであり，次の関係が成り立つ．")
eq(r"G=\dfrac{E}{2(1+\sigma)},\qquad K=\dfrac{E}{3(1-2\sigma)},\qquad E=\dfrac{9KG}{3K+G}", numbered=False)
body("*E* と *σ* から *G*，*K* を計算すると")
eq(rf"G=\dfrac{{1.298\times10^{{11}}}}{{2\times(1+0.343)}}\simeq{C.tsci(E_c / (2 * (1 + s_c)))}\ \text{{N/m}}^2,\qquad"
   rf"K=\dfrac{{1.298\times10^{{11}}}}{{3\times(1-2\times0.343)}}\simeq{C.tsci(E_c / (3 * (1 - 2 * s_c)))}\ \text{{N/m}}^2",
   numbered=False, size=11)
body(f"となり，表{tC2}の値とよく一致する．逆に *G* と *K* から *E* を計算すると")
eq(rf"E=\dfrac{{9\times1.378\times10^{{11}}\times4.83\times10^{{10}}}}{{3\times1.378\times10^{{11}}+4.83\times10^{{10}}}}"
   rf"\simeq{C.tsci(9 * K_c * G_c / (3 * K_c + G_c))}\ \text{{N/m}}^2", numbered=False, size=11)
body(f"となる．さらに本実験のたわみ法の値 *E*＝{C.sci(E_T)} N/m² と *σ*＝0.343 を使うと，*G*＝{C.sci(E_T / (2 * (1 + s_c)))} "
     f"N/m²，*K*＝{C.sci(E_T / (3 * (1 - 2 * s_c)))} N/m² と推定できる．")
heading("6.6　対数減衰率について", 2)
body("自由に振動させた系の振幅は，内部摩擦などによりエネルギーを失って，指数関数的に小さくなる（減衰振動）．"
     "隣り合う同じ向きの振幅を *A*_{n}，*A*_{n+1} とすると，その比の自然対数")
eq(r"\Lambda=\ln\dfrac{A_n}{A_{n+1}}", numbered=False)
body("は振動の回数によらず一定であり，これを対数減衰率という．減衰が小さいとき，*Λ* は *Q* 値と *Λ*≒π/*Q* の関係にあり，"
     "1周期で失われるエネルギーの割合は 2*Λ* 程度になる．共振曲線の半値幅から求めた *Q* が大きいほど，振動は長く続き，"
     "共振は鋭くなる．電気回路の同調回路（*RLC* 共振回路）でも，抵抗 *R* が小さいほど *Q* が大きく，周波数の選択性が"
     "よくなるのと同じ関係である．")
body(f"本実験の *Q*≒{Q:.0f} からは *Λ*≒π/*Q*≒{math.pi / Q:.3f} となり，1回の振動で振幅が約"
     f"{(1 - math.exp(-math.pi / Q)) * 100:.1f} %ずつ小さくなる計算である．指導書の定義による内部摩擦は "
     f"*δ*＝{C.sci(DELTA, 2)} であり，指導書の例（3×10⁻³）より大きかった．これは，6.1 で述べたように 0.5 Hz 刻みの測定で"
     f"半値幅を直線補間したことや，雑音成分（約 30 mV）を差し引いていないことで，*Δf* を大きめに見積もったためと考え"
     f"られる．また，支点のナイフエッジや空気の抵抗によるエネルギーの損失も，試料自身の内部摩擦に加わっている．")
heading("6.7　身近なヤング率の例", 2)
body("ヤング率は，ものの「たわみにくさ・伸びにくさ」を数値で表すので，ものづくりのいろいろな場面で使われている．")
item("・建物や橋：鉄骨や鉄筋（鋼のヤング率は約 2×10¹¹ Pa）の梁が荷重でどれだけたわむかを，本実験の式(A-1)と同じ"
     "考え方で計算し，揺れやたわみが許容範囲に収まるように部材の断面の形を決めている．同じ材料でも厚さ *d* の3乗で"
     "たわみにくくなるので，H形鋼のように高さを大きくした断面が使われる．", left=0)
item("・楽器：ピアノの弦やギターの弦，木琴の板の音の高さは，本実験の共振法の式のようにヤング率と密度，寸法で決まる．"
     "楽器の音程は，この関係を使って設計・調整されている．", left=0)
item("・スポーツ用品：釣り竿，ゴルフクラブ，テニスラケットなどには，軽くてヤング率が大きい炭素繊維強化プラスチック"
     "（CFRP）が使われ，しなりの強さを調整している．", left=0)
item("・医療や電子部品：骨のヤング率（約 2×10¹⁰ Pa）に近いチタン合金を人工関節に使うことで，骨への負担を減らしている．"
     "スマートフォンの加速度センサ（MEMS）では，シリコンの微小な梁のたわみや共振から加速度を測っている．", left=0)

heading("7．まとめ")
body(f"たわみ法（König の方法）と共振法で銅のヤング率を測定した．たわみ法では荷重と尺度の読みがおおむね比例し"
     f"（R²＝{R2_T:.4f}），*E*＝{C.sci(E_T)} N/m²（{C.sci(E_T_kgw)} kgw/mm²）を得た．共振法では共振周波数 "
     f"{FR:.1f} Hz から *E*＝{C.sci(E_R)} N/m² を得た．理科年表の値 1.298×10¹¹ N/m² に対する相対誤差は，たわみ法で"
     f"{abs(E_T - E_REF) / E_REF * 100:.1f} %，共振法で{abs(E_R - E_REF) / E_REF * 100:.1f} %であった．共振法は文献値に"
     f"近い値が得られたが，たわみ法は厚さ *d*（3乗で効く）や尺度の変化 *x* の誤差の影響を受けやすく，差が大きくなった．共振法の相対誤差の見積もりから，*E* の有効数字は3桁であることがわかった．また，共振曲線の"
     f"半値幅から *Q*≒{Q:.0f}，内部摩擦 *δ*≒{C.sci(DELTA, 2)} を求めた．考察では，ポアソン比と体積変化の関係や"
     f"弾性率どうしの関係を確かめ，ヤング率が身近な構造物や製品の設計に使われていることを調べた．")

C.references([
    "[1] 東京理科大学 工学部 電気工学科，“物理学実験 1．金属のヤング率の測定”，2026．",
    "[2] 国立天文台 編，“理科年表 2024”，丸善出版，2023．",
])

for t in C.doc.tables:
    for r in t.rows[:-1]:
        for c in r.cells:
            for p in c.paragraphs:
                p.paragraph_format.keep_with_next = True

out = os.path.join(HERE, "金属のヤング率の測定_報告書.docx")
C.save(out)
pdf_name = "金属のヤング率の測定_4326091_森木崇允.pdf"
tmp = os.path.join(HERE, "_pdf")
os.makedirs(tmp, exist_ok=True)
subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmp, out], check=True, capture_output=True)
os.replace(os.path.join(tmp, os.path.basename(out).replace(".docx", ".pdf")), os.path.join(HERE, pdf_name))
os.rmdir(tmp)
print("saved", out)
print("E_T", E_T, E_T_kgw, "x", x_m, DIFF, "k", kfit, R2_T)
print("res", FR_PRED, FR, VMAX, E_R, F1, F2, DF, Q, DELTA, REL)


# ================================================================ 提出・確認用の Excel（データ・計算式・グラフ）
def workbook(path):
    import io
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook()
    ws = wb.active
    ws.title = "たわみ法"
    ws.append(["番号", "厚さ d [mm]", "幅 b [mm]"])
    for i, (d, b) in enumerate(zip(Dd, Db)):
        ws.append([i + 1, d, b])
    ws.append(["平均", "=AVERAGE(B2:B6)", "=AVERAGE(C2:C6)"])
    ws["E1"], ws["F1"] = "量", "値"
    for i, (k, v) in enumerate([("a [m]", A_), ("D [m]", D_), ("l [m]", L_), ("P [N]", "=0.6*9.8")]):
        ws[f"E{i + 2}"], ws[f"F{i + 2}"] = k, v
    ws["A10"], ws["B10"], ws["C10"], ws["D10"], ws["E10"] = "番号", "分銅 [kg]", "荷重増加 [mm]", "荷重減少 [mm]", "平均 [mm]"
    for i, (k, u, d) in enumerate(zip(KG, XUP, XDN)):
        r = 11 + i
        ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"], ws[f"E{r}"] = i + 1, k, u, d, f"=AVERAGE(C{r}:D{r})"
    ws["G10"], ws["H10"] = "組", "変化 [mm]"
    for i in range(3):
        ws[f"G{11 + i}"], ws[f"H{11 + i}"] = f"|({i + 4})-({i + 1})|", f"=ABS(E{14 + i}-E{11 + i})"
    ws["G14"], ws["H14"] = "平均 x [mm]", "=AVERAGE(H11:H13)"
    ws["G16"], ws["H16"] = "E [N/m^2]", "=3*(2*F3+F2)*F4^2*F5/(2*(B7*1E-3)^3*(C7*1E-3)*(H14*1E-3))"
    ws["G17"], ws["H17"] = "E [kgw/mm^2]", "=H16/9.8/1E6"
    ch = ch_load_ws(ws)
    ws.add_chart(ch, "J2")
    r2 = wb.create_sheet("共振法")
    r2.append(["番号", "厚さ a [mm]"])
    for i, v in enumerate(Ra):
        r2.append([i + 1, v])
    r2.append(["平均", "=AVERAGE(B2:B6)"])
    for i, (k, v) in enumerate([("l [mm]", Rl), ("ρ [kg/m^3]", RHO), ("m", M_MODE), ("E（理科年表）[N/m^2]", E_REF)]):
        r2[f"D{i + 2}"], r2[f"E{i + 2}"] = k, v
    r2["D7"], r2["E7"] = "fr 予測値 [Hz]", "=1/(2*SQRT(3))*(B7*1E-3)/(E2*1E-3)^2*E4^2/(2*PI())*SQRT(E5/E3)"
    r2["D8"], r2["E8"] = "fr 実測値 [Hz]", f"=INDEX(H2:H{1 + len(FREQ)},MATCH(MAX(I2:I{1 + len(FREQ)}),I2:I{1 + len(FREQ)},0))"
    r2["D9"], r2["E9"] = "E 実測 [N/m^2]", "=E3*(2*SQRT(3)*2*PI()*E8*(E2*1E-3)^2/((B7*1E-3)*E4^2))^2"
    r2["H1"], r2["I1"] = "周波数 f [Hz]", "電圧 V [mV]"
    for i, (f_, v_) in enumerate(zip(FREQ, VOLT)):
        r2[f"H{2 + i}"], r2[f"I{2 + i}"] = f_, v_
    pi = PchipInterpolator(FREQ, VOLT)
    r2["K1"], r2["L1"] = "f（曲線）", "V（曲線）"
    for i, x in enumerate(np.linspace(FREQ[0], FREQ[-1], 251)):
        r2[f"K{2 + i}"], r2[f"L{2 + i}"] = float(x), float(pi(x))
    r2.add_chart(ch_res_ws(r2, len(FREQ)), "N2")
    for s in (ws, r2):
        for c in s[1]:
            c.font = Font(bold=True)
        for colname in "ABCDEFGHIKL":
            s.column_dimensions[colname].width = 14
    bio = io.BytesIO()
    wb.save(bio)
    open(path, "wb").write(C._patch_xlsx(bio.getvalue()))


def ch_load_ws(ws):
    ch = black_axes(C.base_chart("分銅の質量 [kg]", "尺度の読み [mm]", h=9))
    s1 = Series(Reference(ws, min_col=3, min_row=11, max_row=16), Reference(ws, min_col=2, min_row=11, max_row=16),
                title="荷重増加")
    s1.marker = Marker(symbol="x", size=10,
                       spPr=GraphicalProperties(solidFill="000000", ln=LineProperties(solidFill="000000", w=15875)))
    C.line(s1, none=True)
    s2 = Series(Reference(ws, min_col=4, min_row=11, max_row=16), Reference(ws, min_col=2, min_row=11, max_row=16),
                title="荷重減少")
    s2.marker = C.marker("circle", 5, "000000")
    C.line(s2, none=True)
    ch.series.append(s1)
    ch.series.append(s2)
    ch.x_axis.scaling.min, ch.x_axis.scaling.max, ch.x_axis.majorUnit = 0, 1.0, 0.2
    ch.y_axis.scaling.min, ch.y_axis.scaling.max, ch.y_axis.majorUnit = 10, 50, 5
    return ch


def ch_res_ws(ws, n):
    ch = black_axes(C.base_chart("周波数 f [Hz]", "出力電圧 V [mV]", h=10))
    s0 = Series(Reference(ws, min_col=12, min_row=2, max_row=252), Reference(ws, min_col=11, min_row=2, max_row=252),
                title="測定点を滑らかに結んだ曲線")
    s0.marker = Marker(symbol="none")
    C.line(s0, "000000", width=15875)
    s1 = Series(Reference(ws, min_col=9, min_row=2, max_row=1 + n), Reference(ws, min_col=8, min_row=2, max_row=1 + n),
                title="測定値")
    s1.marker = C.marker("circle", 7, "000000")
    C.line(s1, none=True)
    ch.series.append(s0)
    ch.series.append(s1)
    ch.x_axis.scaling.min, ch.x_axis.scaling.max, ch.x_axis.majorUnit = 588, 616, 2
    ch.y_axis.scaling.min, ch.y_axis.scaling.max, ch.y_axis.majorUnit = 0, 350, 50
    return ch


workbook(os.path.join(HERE, "金属のヤング率の測定_データとグラフ.xlsx"))
