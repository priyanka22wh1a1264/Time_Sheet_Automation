"""
Lookup building (the XLOOKUP equivalent) and status classification.
"""

from src.loaders import norm
from src import config


def build_lookup(table, key_header, val_header):
    """
    Return a dict {normalised key -> value}, like XLOOKUP(key, key_col, val_col).
    First occurrence of a key wins (matches XLOOKUP default behaviour).
    """
    key_i = table.col(key_header)
    val_i = table.col(val_header)
    out = {}
    for r in table.data:
        if key_i >= len(r):
            continue
        k = r[key_i]
        if k is None or norm(k) == "":
            continue
        nk = norm(k)
        if nk not in out:
            out[nk] = r[val_i] if val_i < len(r) else None
    return out


def lookup(mapping, value):
    """Look a value up in a prepared mapping; return NOT_FOUND if absent."""
    return mapping.get(norm(value), config.NOT_FOUND)


# --- order-insensitive NAME matching (for OL -> SPOC) ------------------------
# People's names appear in different word orders across files
# (e.g. "Muralidhar Ramaswamy" vs "Ramaswamy Muralidhar"). For name lookups we
# key on the sorted set of words so either order matches the same person.

def name_key(value):
    """A name reduced to its sorted lowercase words, so word order doesn't matter."""
    return " ".join(sorted(norm(value).split()))


def build_name_lookup(table, key_header, val_header):
    """Like build_lookup, but keyed by name_key (order-insensitive)."""
    key_i = table.col(key_header)
    val_i = table.col(val_header)
    out = {}
    for r in table.data:
        if key_i >= len(r):
            continue
        k = r[key_i]
        if k is None or norm(k) == "":
            continue
        nk = name_key(k)
        if nk and nk not in out:
            out[nk] = r[val_i] if val_i < len(r) else None
    return out


def name_lookup(mapping, value):
    """Look up a name order-insensitively; return NOT_FOUND if absent."""
    return mapping.get(name_key(value), config.NOT_FOUND)


def classify(status):
    """Map a Time_Sheet_Status value into one report bucket (see config.STATUS_RULES)."""
    s = norm(status)
    for bucket, keywords in config.STATUS_RULES:
        if any(k in s for k in keywords):
            return bucket
    return config.DEFAULT_BUCKET
