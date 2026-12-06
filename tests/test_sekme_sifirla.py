"""Sekmeyi sıfırla: yalnız aracın çalışma kopyaları silinir; mizan / öğrenilen / iç dosyalar kalır.
python tests/test_sekme_sifirla.py — sahte veri."""
import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))


def test_sifirla():
    d = Path(tempfile.mkdtemp())
    os.environ["FIS_DATA"], os.environ["FIS_FIRMALAR"] = str(d / "data"), str(d / "firmalar")
    from fastapi.testclient import TestClient
    from app import main
    main.DATA_DIR = d / "data"
    c = TestClient(main.app)
    f = main.DATA_DIR / "f1"
    (f / "fatura" / "pdf_satis").mkdir(parents=True)
    (f / "fatura" / "pdf_alis").mkdir(parents=True)
    (f / "fatura" / "liste.xlsx").write_bytes(b"x")
    (f / "fatura" / "_ic.json").write_text("{}")
    (f / "fatura" / "pdf_satis" / "a.xml").write_bytes(b"<x/>")
    (f / "fatura" / "pdf_alis" / "b.pdf").write_bytes(b"%PDF")
    (f / "mizan.xlsx").write_bytes(b"m")
    (f / "fatura_gider_ogrenme.json").write_text("{}")
    r = c.post("/api/firma/f1/sifirla/fatura", json={"yon": "satis"}).json()
    assert r == {"ok": True, "belge": 1, "pdf": 1}, r
    assert not (f / "fatura" / "liste.xlsx").exists() and not (f / "fatura" / "pdf_satis" / "a.xml").exists()
    for kalan in ("fatura/_ic.json", "fatura/pdf_alis/b.pdf", "mizan.xlsx", "fatura_gider_ogrenme.json"):
        assert (f / kalan).exists(), kalan


if __name__ == "__main__":
    test_sifirla()
    print("1/1 kontrol gecti")
