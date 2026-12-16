"""最大子数组和问题的多种求解算法（纯 Python）。

问题：给定整数数组 a[0..n-1]，求其某个非空连续子数组的最大元素和。
实现：三次方暴力、平方暴力、分治、Kadane（动态规划）。
"""
from __future__ import annotations


def max_subarray_cubic(a):
    """三次方暴力枚举：枚举 i、j 并重新累加区间和，O(n^3)。"""
    n = len(a)
    best = None
    for i in range(n):
        for j in range(i, n):
            s = 0
            for k in range(i, j + 1):
                s += a[k]
            if best is None or s > best:
                best = s
    return best


def max_subarray_quadratic(a):
    """平方暴力枚举：固定起点 i，向后增量累加，O(n^2)。"""
    n = len(a)
    best = None
    for i in range(n):
        s = 0
        for j in range(i, n):
            s += a[j]
            if best is None or s > best:
                best = s
    return best


def _max_crossing(a, lo, mid, hi):
    """计算跨越中点 mid 的最大子数组和，O(n)。"""
    left_sum = float("-inf")
    s = 0
    for i in range(mid, lo - 1, -1):
        s += a[i]
        if s > left_sum:
            left_sum = s
    right_sum = float("-inf")
    s = 0
    for j in range(mid + 1, hi + 1):
        s += a[j]
        if s > right_sum:
            right_sum = s
    return left_sum + right_sum


def _max_sub_dc(a, lo, hi):
    if lo == hi:
        return a[lo]
    mid = (lo + hi) // 2
    left = _max_sub_dc(a, lo, mid)
    right = _max_sub_dc(a, mid + 1, hi)
    cross = _max_crossing(a, lo, mid, hi)
    return max(left, right, cross)


def max_subarray_divide_conquer(a):
    """分治法：T(n)=2T(n/2)+O(n)，O(n log n)。"""
    return _max_sub_dc(a, 0, len(a) - 1)


def max_subarray_kadane(a):
    """Kadane 动态规划：单次线性扫描，O(n) 时间、O(1) 空间。"""
    best = cur = a[0]
    for x in a[1:]:
        cur = x if cur < 0 else cur + x
        if cur > best:
            best = cur
    return best


ALGORITHMS = {
    "cubic": max_subarray_cubic,
    "quadratic": max_subarray_quadratic,
    "divide_conquer": max_subarray_divide_conquer,
    "kadane": max_subarray_kadane,
}
