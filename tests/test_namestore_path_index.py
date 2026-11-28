"""Compact override membership must be exact, including hash collisions."""
from pptx_finder import namestore, search


def test_override_membership_verifies_full_paths_on_hash_collision(tmp_path, monkeypatch):
    monkeypatch.setattr(namestore, "_path_hash", lambda key: 0)
    builder = namestore.NameStoreBuilder()
    try:
        builder.add("C:/work/Alpha.pptx", 1, 10)
        builder.add("C:/other/Beta.pptx", 2, 20)
        path = builder.write()
    finally:
        builder.close()
    import os
    with namestore.NameStore(path) as store:
        keys = store.path_keys()
        assert os.path.normcase("C:/work/Alpha.pptx") in keys
        assert os.path.normcase("C:/other/Beta.pptx") in keys
        assert os.path.normcase("C:/work/Beta.pptx") not in keys
        assert os.path.normcase("C:/other/Alpha.pptx") not in keys
        assert store.path_keys() is keys
        assert len(keys) == 2


def test_later_layers_override_metadata_and_type_even_with_colliding_hashes(tmp_path, monkeypatch):
    monkeypatch.setattr(namestore, "_path_hash", lambda key: 0)
    stores = []
    for i, entries in enumerate([
        [("C:/work/m6-a.pptx", 10), ("C:/work/m6-b.pptx", 20)],
        [("C:/work/m6-a.pptx", 100)],
        [("C:/work/m6-a.pptx", 1000)],
    ]):
        builder = namestore.NameStoreBuilder()
        try:
            for name, size in entries:
                builder.add(name, size, 10+i)
            path = builder.write(kind=namestore.KINDS[i])
        finally:
            builder.close()
        stores.append(namestore.NameStore(path))
    try:
        rows = search.search_names(stores, "m6-", exact_match=True, exists=lambda p: True)
        assert {r.name: r.size for r in rows} == {"m6-a.pptx": 1000, "m6-b.pptx": 20}
        rows = search.search_names(stores, "size:<50 m6-", exact_match=True, exists=lambda p: True)
        assert [r.name for r in rows] == ["m6-b.pptx"]
    finally:
        for store in stores:
            store.close()
