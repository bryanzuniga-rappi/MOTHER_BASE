"""Lossless, ordered mutable records with shared immutable column layouts.

Only storage changes: values, shallow-copy semantics and insertion order match
the mappings supplied by the planner. No allocation rules live in this module.
"""
from collections.abc import MutableMapping
from functools import lru_cache
import sys


class _Layout:
    __slots__ = ("keys", "index")

    def __init__(self, keys):
        self.keys = tuple(sys.intern(key) if isinstance(key, str) else key for key in keys)
        self.index = {key: index for index, key in enumerate(self.keys)}


@lru_cache(maxsize=256)
def _layout(keys):
    return _Layout(keys)


@lru_cache(maxsize=1024)
def _extended(layout, key):
    return _layout((*layout.keys, key))


_MISSING = object()


class CompactRow(MutableMapping):
    __slots__ = ("_layout", "_values")

    def __init__(self, source=(), **kwargs):
        if isinstance(source, CompactRow):
            self._layout = source._layout
            self._values = source._values.copy()
        elif isinstance(source, dict):
            self._layout = _layout(tuple(source))
            self._values = list(source.values())
        else:
            self._layout = _layout(())
            self._values = []
            self.update(source)
        if kwargs:
            self.update(kwargs)

    def __getitem__(self, key):
        return self._values[self._layout.index[key]]

    def __setitem__(self, key, value):
        index = self._layout.index.get(key)
        if index is None:
            self._layout = _extended(self._layout, key)
            self._values.append(value)
        else:
            self._values[index] = value

    def __delitem__(self, key):
        index = self._layout.index[key]
        keys = self._layout.keys
        self._layout = _layout(keys[:index] + keys[index + 1:])
        del self._values[index]

    def __iter__(self):
        return iter(self._layout.keys)

    def __len__(self):
        return len(self._values)

    def __contains__(self, key):
        return key in self._layout.index

    def get(self, key, default=None):
        index = self._layout.index.get(key)
        return default if index is None else self._values[index]

    def setdefault(self, key, default=None):
        index = self._layout.index.get(key)
        if index is not None:
            return self._values[index]
        self[key] = default
        return default

    def pop(self, key, default=_MISSING):
        index = self._layout.index.get(key)
        if index is None:
            if default is _MISSING:
                raise KeyError(key)
            return default
        value = self._values[index]
        del self[key]
        return value

    def clear(self):
        self._layout = _layout(())
        self._values = []

    def copy(self):
        return type(self)(self)

    def __repr__(self):
        return repr(dict(self))

    def __reduce__(self):
        return (type(self), (dict(self),))


class ReferencePool:
    """Run-local bounded deduplication of immutable source/reference sets."""
    __slots__ = ("_sets", "limit")

    def __init__(self, limit=8192):
        self._sets = {}
        self.limit = limit

    def add(self, values, value):
        if value in values:
            return values
        result = values | frozenset((value,))
        found = self._sets.get(result)
        if found is not None:
            return found
        if len(self._sets) < self.limit:
            self._sets[result] = result
        return result
