"""Fatura sekmesinde belge alanına atılmış metin PDF'i: belge_oku 'sayfalar'ı str listesi verir;
işleme düşmemeli ('str' object has no attribute 'get').  Sahte veri."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app import isleyici  # noqa: E402


def test_str_sayfalar_dusurmez():
    metin = "e-FATURA\nFatura No: ABC2026000000001\nFatura Tarihi: 05.11.2026\nSAYIN ÖRNEK ALICI LTD"
    ham = [{"dosya": "a.pdf", "tur": "pdf", "ham_metin": metin, "tablolar": [], "sayfalar": [metin]}]
    isleyici._pdf_gercek_fatura_ham(ham, "satis")
    isleyici._pdf_gercek_faturalar(ham, "satis")


if __name__ == "__main__":
    test_str_sayfalar_dusurmez()
    print("1/1 kontrol gecti")
