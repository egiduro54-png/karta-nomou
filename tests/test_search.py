"""Έλεγχος της αναζήτησης (search.py) στα πραγματικά δεδομένα της εφαρμογής.

Εκτέλεση:  python -m pytest tests/test_search.py -v
"""
import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from search import index_text, matches, search  # noqa: E402

df = pd.read_parquet(ROOT / 'data' / 'cards_public.parquet')
INDEXES = [index_text(t) for t in df['Τίτλος'] + ' ' + df['issue']]


def count(query: str) -> int:
    return sum(search(query, INDEXES))


def test_same_count_for_all_endings():
    counts = {q: count(q) for q in ['νοσοκομεία', 'νοσοκομείο', 'νοσοκομείων', 'ΝΟΣΟΚΟΜΕΙΑ']}
    assert len(set(counts.values())) == 1, counts
    assert counts['νοσοκομεία'] > 0


def test_taxi_not_inside_word():
    assert not matches('ταξί', index_text('Ρυθμίσεις για συνταξιοδοτικές παροχές'))


def test_taxi_not_taxi_class():
    assert not matches('ταξί', index_text('Φορολογική μεταρρύθμιση για τη μεσαία τάξη'))
    found = [t for t, ok in zip(df['Τίτλος'], search('ταξί', INDEXES)) if ok]
    assert any('Εκσυγχρονισμός και αναβάθμιση μεταφορών' in t for t in found), found
    assert not any('τάξη' in t for t in found), found


def test_short_word_endings():
    assert count('τάξης') == count('τάξη') > 0
    assert matches('χώρα', index_text('των νοσοκομείων της χώρας'))


def test_prefix_finds_word():
    assert matches('συνταξ', index_text('Ρυθμίσεις για συνταξιοδοτικές παροχές'))


def test_all_words_must_match():
    ix = index_text('Ενίσχυση των νοσοκομείων της χώρας')
    assert matches('νοσοκομεία χώρα', ix)
    assert not matches('νοσοκομεία σχολεία', ix)
