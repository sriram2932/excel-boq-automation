"""Turn a money amount into words, for the cover sheet.

A tender summary usually states the total in words as well as figures.
This writes that line. It handles amounts up to hundreds of millions,
which covers any BOQ I am likely to price.
"""

from __future__ import annotations

from decimal import Decimal

ONES = [
    "zero", "one", "two", "three", "four", "five", "six", "seven", "eight",
    "nine", "ten", "eleven", "twelve", "thirteen", "fourteen", "fifteen",
    "sixteen", "seventeen", "eighteen", "nineteen",
]
TENS = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy",
        "eighty", "ninety"]


def _under_thousand(number: int) -> str:
    parts = []
    if number >= 100:
        parts.append(f"{ONES[number // 100]} hundred")
        number %= 100
    if number >= 20:
        word = TENS[number // 10]
        if number % 10:
            word += f"-{ONES[number % 10]}"
        parts.append(word)
    elif number:
        parts.append(ONES[number])
    return " ".join(parts)


def number_in_words(number: int) -> str:
    if number < 0:
        raise ValueError("number_in_words does not handle negatives")
    if number == 0:
        return "zero"
    scales = [(1_000_000, "million"), (1_000, "thousand")]
    parts = []
    for value, label in scales:
        if number >= value:
            parts.append(f"{_under_thousand(number // value)} {label}")
            number %= value
    if number:
        parts.append(_under_thousand(number))
    return " ".join(parts)


def money_in_words(amount: Decimal, currency: str = "Singapore dollars") -> str:
    """For example: 'One million two hundred ... Singapore dollars and fifty cents only.'"""
    if amount < 0:
        raise ValueError("money_in_words does not handle negatives")
    dollars = int(amount)
    cents = int((amount - dollars) * 100)
    text = f"{number_in_words(dollars)} {currency}"
    if cents:
        text += f" and {number_in_words(cents)} cent" + ("s" if cents != 1 else "")
    return text[0].upper() + text[1:] + " only."
