# -*- coding: utf-8 -*-
"""
وحدة التفقيط الإنجليزي فقط (English Amount-to-Words) بالريال السعودي والهللة.
"""

_EN_ONES = [
    "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine",
    "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen",
    "Seventeen", "Eighteen", "Nineteen"
]
_EN_TENS = [
    "", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"
]
_EN_SCALES = ["", "Thousand", "Million", "Billion"]


def _en_chunk(n: int) -> str:
    parts = []
    if n >= 100:
        parts.append(_EN_ONES[n // 100] + " Hundred")
        n %= 100
    if n >= 20:
        t = _EN_TENS[n // 10]
        o = _EN_ONES[n % 10]
        parts.append(f"{t}-{o}" if o else t)
    elif n > 0:
        parts.append(_EN_ONES[n])
    return " ".join(parts)


def number_to_words_en(amount: float) -> str:
    val = round(float(amount), 2)
    if val < 0:
        return "Negative " + number_to_words_en(abs(val))
    whole = int(val)
    halalas = int(round((val - whole) * 100))
    if halalas == 100:
        whole += 1
        halalas = 0

    if whole == 0:
        whole_words = "Zero"
    else:
        chunks = []
        temp = whole
        scale_idx = 0
        while temp > 0:
            rem = temp % 1000
            if rem > 0:
                c_str = _en_chunk(rem)
                if _EN_SCALES[scale_idx]:
                    c_str += " " + _EN_SCALES[scale_idx]
                chunks.append(c_str)
            temp //= 1000
            scale_idx += 1
        whole_words = " ".join(reversed(chunks))

    riyal_unit = "Saudi Riyal" if whole == 1 else "Saudi Riyals"
    if halalas > 0:
        halala_words = _en_chunk(halalas)
        halala_unit = "Halala" if halalas == 1 else "Halalas"
        return f"Only {whole_words} {riyal_unit} and {halala_words} {halala_unit}."
    return f"Only {whole_words} {riyal_unit}."
