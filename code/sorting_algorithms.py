"""经典排序算法实现（纯 Python，用于算法效率实验）。

包含：插入排序、归并排序、快速排序（随机/首元素基准）、堆排序。
所有函数输入一个序列，返回一个新的已排序列表，不修改入参。
"""
from __future__ import annotations

import random


def insertion_sort(a):
    """插入排序：平均/最坏 O(n^2)，最好 O(n)，稳定，原地。"""
    arr = list(a)
    for i in range(1, len(arr)):
        key = arr[i]
        j = i - 1
        while j >= 0 and arr[j] > key:
            arr[j + 1] = arr[j]
            j -= 1
        arr[j + 1] = key
    return arr


def _merge(left, right):
    """合并两个已排序序列。"""
    res = []
    i = j = 0
    nl, nr = len(left), len(right)
    append = res.append
    while i < nl and j < nr:
        if left[i] <= right[j]:
            append(left[i])
            i += 1
        else:
            append(right[j])
            j += 1
    if i < nl:
        res.extend(left[i:])
    if j < nr:
        res.extend(right[j:])
    return res


def merge_sort(a):
    """归并排序：最好/平均/最坏均为 O(n log n)，稳定，需 O(n) 额外空间。"""
    arr = list(a)
    if len(arr) <= 1:
        return arr
    mid = len(arr) // 2
    return _merge(merge_sort(arr[:mid]), merge_sort(arr[mid:]))


def _sift_down(arr, start, end):
    """在 arr[start:end] 上做下沉操作，维护大顶堆。"""
    root = start
    while True:
        child = 2 * root + 1
        if child >= end:
            break
        if child + 1 < end and arr[child] < arr[child + 1]:
            child += 1
        if arr[root] < arr[child]:
            arr[root], arr[child] = arr[child], arr[root]
            root = child
        else:
            break


def heap_sort(a):
    """堆排序：最坏/平均 O(n log n)，原地 O(1)，不稳定。"""
    arr = list(a)
    n = len(arr)
    for i in range(n // 2 - 1, -1, -1):
        _sift_down(arr, i, n)
    for end in range(n - 1, 0, -1):
        arr[0], arr[end] = arr[end], arr[0]
        _sift_down(arr, 0, end)
    return arr


def _partition_first(arr, lo, hi):
    """Lomuto 划分，以 arr[lo] 为基准。"""
    pivot = arr[lo]
    i = lo + 1
    for j in range(lo + 1, hi + 1):
        if arr[j] < pivot:
            arr[i], arr[j] = arr[j], arr[i]
            i += 1
    arr[lo], arr[i - 1] = arr[i - 1], arr[lo]
    return i - 1


def _partition_random(arr, lo, hi, rng):
    """随机选取基准后再按 Lomuto 方式划分。"""
    r = rng.randint(lo, hi)
    arr[lo], arr[r] = arr[r], arr[lo]
    return _partition_first(arr, lo, hi)


def _quick_sort(arr, lo, hi, rng, randomize):
    """原地快速排序；对较长子区间迭代、较短子区间递归，控制栈深。"""
    while lo < hi:
        if randomize:
            p = _partition_random(arr, lo, hi, rng)
        else:
            p = _partition_first(arr, lo, hi)
        if p - lo < hi - p:
            _quick_sort(arr, lo, p - 1, rng, randomize)
            lo = p + 1
        else:
            _quick_sort(arr, p + 1, hi, rng, randomize)
            hi = p - 1


def quick_sort(a, seed=12345, randomize=True):
    """快速排序：平均 O(n log n)，最坏 O(n^2)，期望 O(log n) 栈空间，不稳定。"""
    arr = list(a)
    rng = random.Random(seed)
    _quick_sort(arr, 0, len(arr) - 1, rng, randomize)
    return arr


def quick_sort_first_pivot(a):
    """固定以首元素为基准的快速排序（用于演示有序输入下的最坏情况）。"""
    return quick_sort(a, randomize=False)
