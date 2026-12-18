"""紙本排序引導：把照掃描順序疊好的需求單，照殘值處理清冊的順序排好（分堆發牌法，程式一張一張告訴你放第幾堆）。

做法（基數排序）：每張紙要排到的位置 r（0 起算）用 k 進位表示，從個位數開始，一輪看一位：
整疊從最上面一張一張拿，放到「第 d 堆」最上面（正面朝上）；發完一輪照指定順序把堆疊起來，再發下一輪。
每一輪發牌都會讓同一堆裡的順序上下顛倒，所以每輪疊起來的順序（第 1 堆在上或第 k 堆在上）由程式算好，
最後一輪疊完，由上到下就是清冊順序。k 堆、N 張要發的輪數是 N 用 k 進位的位數（k² ≥ N 就兩輪）。
"""
from __future__ import annotations

from dataclasses import dataclass
from itertools import product


@dataclass
class Pass:
    deal: list        # 這一輪由上往下拿到的每一張：(sheet, 堆號 0 起算)
    top_first: bool   # 疊起來時：True＝第 1 堆在最上面；False＝第 k 堆在最上面


def n_passes(n: int, k: int) -> int:
    p, cap = 1, k
    while cap < n:
        p, cap = p + 1, cap * k
    return p


def _simulate(stack, pos, k, passes, orders):
    plan = []
    for p in range(passes):
        piles = [[] for _ in range(k)]
        deal = []
        for s in stack:
            d = (pos[s] // k ** p) % k
            piles[d].append(s)  # 放到那一堆最上面
            deal.append((s, d))
        idx = range(k) if orders[p] else range(k - 1, -1, -1)
        stack = [s for j in idx for s in reversed(piles[j])]  # 每一堆由上到下＝發的相反順序
        plan.append(Pass(deal, orders[p]))
    return plan, stack


def make_plan(stack: list, target: list, k: int):
    """stack：現在由上到下的紙（任意可比較的識別碼）；target：排好之後由上到下的順序（同一組紙）。
    回傳 [Pass, …]；照著做完由上到下就是 target。"""
    if sorted(map(str, stack)) != sorted(map(str, target)):
        raise ValueError("stack 和 target 不是同一組紙")
    k = max(2, int(k))
    pos = {s: i for i, s in enumerate(target)}
    passes = n_passes(len(stack), k)
    for orders in product((True, False), repeat=passes):  # 每輪疊法上下兩種，挑會排對的（最後一輪固定第 1 堆在上比較好記）
        plan, final = _simulate(list(stack), pos, k, passes, orders)
        if final == list(target):
            return plan
    raise AssertionError("排不出來")  # 理論上不會發生（測試涵蓋）


def suggest_piles(n: int) -> int:
    """建議幾堆：兩輪就排好的最少堆數（最多 10 堆，再多桌上放不下；超過 100 張就三輪）。"""
    k = 2
    while k * k < n and k < 10:
        k += 1
    return k
