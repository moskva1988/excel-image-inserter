from PIL import Image

from app.core.batch_processor import plan_outputs
from app.core.imaging import with_defaults
from app.core.library import ImageLibrary


def photos(folder, names):
    folder.mkdir(parents=True, exist_ok=True)
    out = []
    for n in names:
        Image.new("RGB", (8, 8)).save(folder / n)
        out.append(str(folder / n))
    return out


def test_add_skips_duplicates_and_non_images(tmp_path):
    a, b = photos(tmp_path, ["a.jpg", "b.png"])
    (tmp_path / "notes.txt").write_text("x")
    lib = ImageLibrary()
    assert lib.add([a, b, a, str(tmp_path / "notes.txt"), str(tmp_path / "missing.jpg")]) == 2
    assert lib.add([a]) == 0
    assert lib.paths() == [a, b]


def test_add_folder_is_sorted(tmp_path):
    photos(tmp_path, ["c.jpg", "a.jpg", "b.jpg"])
    photos(tmp_path / "sub", ["z.jpg"])
    lib = ImageLibrary()
    assert lib.add_folder(tmp_path) == 3
    assert [p[-5:] for p in lib.paths()] == ["a.jpg", "b.jpg", "c.jpg"]
    assert lib.add_folder(tmp_path, recursive=True) == 1


def test_replace_keeps_order_and_groups(tmp_path):
    a, b, c = photos(tmp_path, ["a.jpg", "b.jpg", "c.jpg"])
    a2, c2 = photos(tmp_path / "out", ["a.jpg", "c.jpg"])
    lib = ImageLibrary()
    lib.add([a, b])
    g = lib.add_group("Engine room")
    lib.add([c], g)
    lib.replace({a: a2, c: c2})
    assert [g["images"] for g in lib.groups] == [[a2, b], [c2]]


def test_groups_and_moves(tmp_path):
    a, b, c = photos(tmp_path, ["a.jpg", "b.jpg", "c.jpg"])
    lib = ImageLibrary()
    lib.add([a, b, c])
    assert lib.move_image(a, 1) and lib.paths() == [b, a, c]
    assert not lib.move_image(c, 1)
    g = lib.add_group("Deck")
    lib.move_to_group([c, b], g)
    assert [x["images"] for x in lib.groups] == [[a], [b, c]]
    assert lib.move_group(g, -1) and lib.groups[0]["title"] == "Deck"
    lib.flatten()
    assert len(lib.groups) == 1 and lib.paths() == [b, c, a]
    lib.remove([c])
    assert lib.paths() == [b, a]


def test_same_names_from_different_folders_do_not_collide(tmp_path):
    a = photos(tmp_path / "one", ["img.jpg"])[0]
    b = photos(tmp_path / "two", ["img.jpg"])[0]
    out = tmp_path / "out"
    plan = plan_outputs([a, b], str(out), with_defaults({"out_format": "png"}))
    assert [d for _s, d in plan] == [str(out / "img.png"), str(out / "img_2.png")]
    # in place: each photo next to itself
    plan = plan_outputs([a, b], None, with_defaults({}))
    assert plan == [(a, a), (b, b)]
