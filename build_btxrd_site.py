#!/usr/bin/env python3
"""
build_btxrd_site.py - put the BTXRD bone tumour radiographs into your Bone Lesion
Work-up GitHub repository, so the app loads them straight from the site.

  pip3 install pillow
  python3 build_btxrd_site.py ~/Downloads/BTXRD.zip .

The first argument is the BTXRD download from Figshare (the zip, or the folder you
unzipped it to). The second is your bone-lesion-workup repository folder. It writes
a "btxrd" folder there with resized images, deck.json (age, sex, site, view,
pathology and lesion outlines) and a README with the CC BY 4.0 credit.

Options:
  --normals F    normal films per tumour film (default 0.25; 0 = tumours only)
  --max-side N   shrink images whose longest side is over N pixels (default 1400)
  --quality Q    JPEG quality (default 82)
  --seed S       which normal films get picked (default 7)
"""
import argparse, csv, io, json, os, random, re, shutil, sys, zipfile

try:
    from PIL import Image, ImageFile
except ImportError:
    sys.exit("Needs Pillow:  pip3 install pillow")
ImageFile.LOAD_TRUNCATED_IMAGES = True

TUMOURS = ["osteochondroma", "multiple osteochondromas", "simple bone cyst", "giant cell tumor",
           "osteofibroma", "synovial osteochondroma", "other bt", "osteosarcoma", "other mt"]
BONES = ["hand", "ulna", "radius", "humerus", "foot", "tibia", "fibula", "femur", "hip bone"]
JOINTS = ["ankle", "knee", "hip", "wrist", "elbow", "shoulder"]
VIEWS = ["frontal", "lateral", "oblique"]
CREDIT = ("BTXRD (Yao et al., Scientific Data 2025, doi:10.1038/s41597-024-04311-y), CC BY 4.0. "
          "Images resized for the web.")


class Source:
    def __init__(self, path):
        if zipfile.is_zipfile(path):
            self.zip = zipfile.ZipFile(path)
            self.names = [n for n in self.zip.namelist() if not n.endswith("/") and "__MACOSX" not in n]
            inner = [n for n in self.names if n.lower().endswith(".zip")]
            has_data = any(os.path.basename(n).lower() in ("dataset.csv", "dataset.xlsx") for n in self.names)
            if inner and not has_data:  # Figshare's "Download all" wraps the dataset zip in another zip
                import tempfile
                big = max(inner, key=lambda n: self.zip.getinfo(n).file_size)
                print(f"Opening {big} inside the download...")
                tmp = tempfile.NamedTemporaryFile(suffix=".zip", delete=False)
                with self.zip.open(big) as f:
                    shutil.copyfileobj(f, tmp)
                tmp.close()
                self.zip = zipfile.ZipFile(tmp.name)
                self.names = [n for n in self.zip.namelist() if not n.endswith("/") and "__MACOSX" not in n]
        elif os.path.isdir(path):
            self.zip, self.root = None, path
            self.names = [os.path.relpath(os.path.join(d, f), path).replace(os.sep, "/") for d, _, fs in os.walk(path) for f in fs]
        else:
            sys.exit(f"{path} is not a zip file or a folder.")

    def read(self, name):
        if self.zip:
            return self.zip.read(name)
        with open(os.path.join(self.root, name), "rb") as f:
            return f.read()


def norm(k):
    return re.sub(r"[^a-z]", "", str(k).lower())


def load_rows(src):
    csvs = [n for n in src.names if os.path.basename(n).lower() == "dataset.csv"]
    if csvs:
        return list(csv.DictReader(io.StringIO(src.read(csvs[0]).decode("utf-8-sig", errors="replace"))))
    xl = [n for n in src.names if os.path.basename(n).lower() == "dataset.xlsx"]
    if xl:
        try:
            import openpyxl
        except ImportError:
            sys.exit("This download has dataset.xlsx; reading it needs openpyxl:  pip3 install openpyxl")
        ws = openpyxl.load_workbook(io.BytesIO(src.read(xl[0])), read_only=True, data_only=True).active
        rows = list(ws.iter_rows(values_only=True))
        head = [str(h) for h in rows[0]]
        return [dict(zip(head, r)) for r in rows[1:] if r and r[0]]
    sys.exit("No dataset.csv or dataset.xlsx found. Is this the BTXRD download from Figshare?")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("source")
    ap.add_argument("repo")
    ap.add_argument("--normals", type=float, default=0.25)
    ap.add_argument("--max-side", type=int, default=1400)
    ap.add_argument("--quality", type=int, default=82)
    ap.add_argument("--seed", type=int, default=7)
    a = ap.parse_args()

    repo = os.path.expanduser(a.repo)
    if not os.path.isdir(os.path.join(repo, ".git")) or not os.path.exists(os.path.join(repo, "index.html")):
        sys.exit(f"{repo} is not your bone-lesion-workup repository. Run this inside the folder you cloned from GitHub.")
    src = Source(os.path.expanduser(a.source))
    rows = load_rows(src)
    images = {os.path.basename(n): n for n in src.names if "/images/" in "/" + n.lower() and n.lower().endswith((".jpg", ".jpeg", ".png"))}
    annos = {os.path.splitext(os.path.basename(n))[0]: n for n in src.names if "annotation" in n.lower() and n.lower().endswith(".json")}
    if not images:
        sys.exit("No images folder found in the download.")

    def flag(r, name):  # tolerant of "ankle" vs "ankle-joint", "lower limb" vs "lower limbs"
        want = norm(name)
        for k, v in r.items():
            nk = norm(k)
            if nk == want or nk == want + "joint" or nk == want + "s":
                return str(v).strip() in ("1", "1.0", "True")
        return False

    def get(r, name):
        for k, v in r.items():
            if norm(k) == norm(name):
                return "" if v is None else str(v).strip()
        return ""

    cases = []
    for r in rows:
        iid = get(r, "image_id")
        if iid not in images:
            continue
        dx = next((t for t in TUMOURS if flag(r, t)), None)
        cases.append((r, iid, dx))
    if not cases:
        sys.exit("The spreadsheet doesn't match any images in the download.")
    tumours = [c for c in cases if flag(c[0], "tumor") or c[2]]
    normals = [c for c in cases if c not in tumours]
    random.Random(a.seed).shuffle(normals)
    pick = tumours + normals[: round(len(tumours) * a.normals)]

    out = os.path.join(repo, "btxrd")
    img_dir = os.path.join(out, "img")
    if os.path.isdir(img_dir):
        shutil.rmtree(img_dir)
    os.makedirs(img_dir)

    deck, total, skipped, no_outline = [], 0, 0, 0
    for i, (r, iid, dx) in enumerate(pick, 1):
        stem = os.path.splitext(iid)[0]
        name = stem + ".jpg"
        try:
            im = Image.open(io.BytesIO(src.read(images[iid])))
            w0, h0 = im.size
            im = im.convert("L") if im.mode not in ("L", "RGB") else im
            scale = min(1.0, a.max_side / max(im.size))
            if scale < 1:
                im = im.resize((round(im.width * scale), round(im.height * scale)), Image.LANCZOS)
            path = os.path.join(img_dir, name)
            im.save(path, "JPEG", quality=a.quality, optimize=True)
        except Exception as err:
            print(f"  skipping {iid}: {err}")
            skipped += 1
            continue
        total += os.path.getsize(path)
        boxes, polys = [], []
        if stem in annos:
            try:
                j = json.loads(src.read(annos[stem]))
                sx = scale * (w0 / j["imageWidth"]) if j.get("imageWidth") else scale
                sy = scale * (h0 / j["imageHeight"]) if j.get("imageHeight") else scale
                for s in j.get("shapes", []):
                    pts = [(float(x) * sx, float(y) * sy) for x, y in s.get("points", [])]
                    if len(pts) < 2:
                        continue
                    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
                    if s.get("shape_type") == "polygon" and len(pts) >= 3:
                        polys.append([round(v) for p in pts for v in p])
                    boxes.append([round(min(xs), 1), round(min(ys), 1), round(max(xs) - min(xs), 1), round(max(ys) - min(ys), 1)])
            except Exception as err:
                print(f"  outline for {iid} unreadable: {err}")
        is_tumour = flag(r, "tumor") or bool(dx)
        if is_tumour and not boxes:
            no_outline += 1
        deck.append({"f": name, "id": stem, "age": get(r, "age"), "sex": get(r, "gender"),
                     "bones": [b for b in BONES if flag(r, b)], "joints": [j for j in JOINTS if flag(r, j)],
                     "views": [v for v in VIEWS if flag(r, v)], "tumour": int(is_tumour),
                     "malignant": int(flag(r, "malignant")), "dx": dx or "",
                     **({"b": boxes} if boxes else {}), **({"p": polys} if polys else {})})
        if i % 250 == 0:
            print(f"  {i} of {len(pick)} images")

    with open(os.path.join(out, "deck.json"), "w") as f:
        json.dump({"format": "blw-btxrd-1", "credit": CREDIT, "cases": deck}, f, separators=(",", ":"))
    with open(os.path.join(out, "README.md"), "w") as f:
        f.write("# BTXRD images\n\nRadiographs and annotations from BTXRD: Yao S, et al. *A Radiograph Dataset for the "
                "Classification, Localization, and Segmentation of Primary Bone Tumors.* Scientific Data 12, 88 (2025). "
                "https://doi.org/10.1038/s41597-024-04311-y\n\nOriginal dataset: https://doi.org/10.6084/m9.figshare.27865398\n\n"
                "Licence: Creative Commons Attribution 4.0 (https://creativecommons.org/licenses/by/4.0/). "
                f"Changes: {len(deck)} images resized to at most {a.max_side} px and re-encoded as JPEG; outlines rescaled to match.\n")
    n_t = sum(c["tumour"] for c in deck)
    print(f"Done: {len(deck)} images ({n_t} tumours, {len(deck) - n_t} normal), {total / 2**20:.0f} MB, in {out}"
          + (f"; skipped {skipped} unreadable" if skipped else "")
          + (f"; {no_outline} tumour images had no outline file" if no_outline else ""))
    if total > 900 * 2**20:
        print("Warning: GitHub Pages sites are limited to 1 GB. Use --max-side 1100 or --normals 0 to shrink it.")


if __name__ == "__main__":
    main()
