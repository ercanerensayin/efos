"""ortak/efos.json tutarlılık kontrolü (CI'da her derlemede çalışır).

- Dosya geçerli JSON mu?
- Kodda t("x") / T("x") ile zorunlu okunan her metin anahtarı var mı?
- Kodda args("x") / Args("x") ile okunan her yt-dlp anahtarı var mı?
- tOr/TOr ile okunan (yedek metinli) anahtarlar eksikse yalnızca uyarı verir.
"""
import json
import pathlib
import re
import sys

kok = pathlib.Path(__file__).resolve().parent.parent
veri = json.loads((kok / "ortak" / "efos.json").read_text(encoding="utf-8"))
metinler = veri["metinler"]
ytdlp = veri["ytdlp"]

kaynaklar = list((kok / "android-proje").rglob("*.kt")) + list((kok / "windows-proje").rglob("*.cs"))
hatalar, uyarilar = [], []
for dosya in kaynaklar:
    kod = dosya.read_text(encoding="utf-8-sig")
    ad = dosya.relative_to(kok)
    for k in re.findall(r'(?<![A-Za-z])(?:t|T|Ortak\.t|Ortak\.T)\("([A-Za-z0-9_]+)"\)', kod):
        if k not in metinler:
            hatalar.append(f"{ad}: metinler.{k} yok")
    for k in re.findall(r'(?:tOr|TOr)\("([A-Za-z0-9_]+)"', kod):
        if k not in metinler:
            uyarilar.append(f"{ad}: metinler.{k} yok (yedek metin kullanılacak)")
    for k in re.findall(r'(?:args|Args)\("([A-Za-z0-9_]+)"\)', kod):
        if k not in ytdlp:
            hatalar.append(f"{ad}: ytdlp.{k} yok")
    for k in re.findall(r'(?:str|Str)\("([A-Za-z0-9_]+)"\)', kod):
        if k not in veri:
            hatalar.append(f"{ad}: {k} yok")

# Kodda koşullu ifadelerle seçilen yt-dlp anahtarları (regex'in göremediği)
for k in ["ortak", "cikti", "video", "mp3", "orijinalSes", "listeAcik", "listeKapali", "kaliteler", "bicimler"]:
    if k not in ytdlp:
        hatalar.append(f"ytdlp.{k} yok")

for u in sorted(set(uyarilar)):
    print("UYARI:", u)
for h in sorted(set(hatalar)):
    print("HATA:", h)
print(f"{len(kaynaklar)} kaynak dosya, {len(metinler)} metin kontrol edildi.")
sys.exit(1 if hatalar else 0)
