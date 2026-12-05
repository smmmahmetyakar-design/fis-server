"""Üretilen fişler geçmiş/kural dosyasına eklenirken sayfanın kendi başlık düzenine yazılır
(7 sütunlu eski şablonda kayma olup liste okunamaz hale gelmesin).  Sahte veri."""
import sys
import tempfile
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app.kurallar import gecmis_fisler_oku, kural_dosyasina_fis_ekle  # noqa: E402


def test_yedi_sutunlu_sablona_ekleme():
    p = Path(tempfile.mkdtemp()) / "g.xlsx"
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Fiş Aktarım Şablonu"
    ws.append(["FİŞ NO", "FİŞ TARİHİ", "FİŞ AÇIKLAMA", "HESAP KODU", "DETAY AÇIKLAMA", "BORÇ", "ALACAK"])
    ws.append(["1", "2026-01-05", "B", "331.01.001", "KEMAL ORTAKOĞLU", 1000, 0])
    wb.save(p)
    kural_dosyasina_fis_ekle(p, [{"fisno": "00010", "fis_tarih": "2026-10-26", "fis_aciklama": "X",
                                  "hesap": "770.07.001", "evrak_no": "F1", "evrak_tarih": "2026-10-26",
                                  "detay": "KOMİSYON", "borc": 7.98, "alacak": 0}])
    g = gecmis_fisler_oku(p)
    assert [(x["hesap"], x["borc"], x["detay"]) for x in g["satirlar"]] == [
        ("331.01.001", 1000.0, "KEMAL ORTAKOĞLU"), ("770.07.001", 7.98, "KOMİSYON")], g["satirlar"]


if __name__ == "__main__":
    test_yedi_sutunlu_sablona_ekleme()
    print("1/1 kontrol gecti")
