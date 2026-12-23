add_additional_slides(
    prs=prs,

    df_yapilandirma_tutari=df_kk_yapilandirma_tutari,
    df_yapilandirma_qoq=df_kk_yapilandirma_qoq,
    df_yakin_izleme_orani=df_kk_yakin_izleme_orani,
    df_yapilandirma_orani=df_kk_yapilandirma_orani,
    df_stage2_yapilandirma_payi=df_kk_stage2_yapilandirma_payi,

    product_name="Kredi Kartları",
    footer_text="1. Solo bilançolar üzerinden hesaplanmıştır.",

    percent_as_ratio=False,
    chart_mode="fixed",
    chart_border=True
)



add_additional_slides(
    prs=prs,

    df_yapilandirma_tutari=df_perakende_yapilandirma_tutari,
    df_yapilandirma_qoq=df_perakende_yapilandirma_qoq,
    df_yakin_izleme_orani=df_perakende_yakin_izleme_orani,
    df_yapilandirma_orani=df_perakende_yapilandirma_orani,
    df_stage2_yapilandirma_payi=df_perakende_stage2_yapilandirma_payi,

    product_name="Perakende Krediler",
    footer_text="1. Solo bilançolar üzerinden hesaplanmıştır.",

    percent_as_ratio=False,
    chart_mode="fixed",
    chart_border=True
)
