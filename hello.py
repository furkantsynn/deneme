from pptx import Presentation
from generate_powerpoint import generate_powerpoint

# Tek bir PowerPoint nesnesi oluştur
prs = Presentation()


# ==========================================
# SLAYT 1 - PERAKENDE KREDİLER
# ==========================================

generate_powerpoint(
    prs=prs,
    df_plasman=df_plasman,
    df_plasman_ytd=df_plasman_ytd,
    df_takip_bakiye=df_takip_bakiye,
    df_takip_ytd=df_takip_ytd,
    df_takip_orani=df_takip_orani,
    df_plasman_qoq=df_plasman_qoq,
    df_takip_qoq=df_takip_qoq,

    slide_title=(
        "Perakende Krediler Plasman ve Takip Oranı Gelişimi"
    ),

     footer_text=(
    "1. Tüketici kredileri ve kredi katrları toplamından oluşmaktadır. Bilançoda ayrım olmadığı için ticari kredi kartı dahil rakamlardır.\n"
    "2. Solo bilançolar üzerinden hesaplanmıştır.\n"
    "3. Yapı Kredi 2026. 3. çeyrekte 5.3 Mia TL tutarındaki kredilerini kayıttan düşmüştür, ilgili tutar ürün bazlı kırılamamaktadır. ( Akbank 2026 3. çeyrek Tüketici kredileri ve kredi kartıları kayıttan düşme tutarı 2.7 Mia TL, toplam 4.5 Mia TL"),
    

    output_path=None
)


# ==========================================
# SLAYT 2 - KREDİ KARTLARI
# ==========================================

generate_powerpoint(
    prs=prs,
    df_plasman=df_kk_plasman,
    df_plasman_ytd=df_kk_plasman_ytd,
    df_takip_bakiye=df_kk_takip_bakiye,
    df_takip_ytd=df_kk_takip_ytd,
    df_takip_orani=df_kk_takip_orani,
    df_plasman_qoq=df_kk_plasman_qoq,
    df_takip_qoq=df_kk_takip_qoq,

    slide_title=(
        "Kredi Kartları Plasman ve Takip Oranı Gelişimi"
    ),

    footer_text=("1. Bilançoda ayrım olmadığı için ticari kredi kartı dahil rakamlardır. \n"
                "2. Solo bilançolar üzerinden hesaplanmıştır."),

    output_path=None
)


# ==========================================
# POWERPOINT DOSYASINI KAYDET
# ==========================================

prs.save("finansal_rapor.pptx")
