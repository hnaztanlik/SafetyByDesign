st.markdown("---")
st.subheader("6. İleri Klas Onayı, Alternatif Yakıtlar, Yangın Yükü & Raporlama Merkezi" if lang_code == "TR" else "6. Advanced Class Approval, Alternative Fuels, Fire Load & Reporting")

adv_tabs = st.tabs([
    "🌬️ IMO Weather Criterion (b/a >= 1)",
    "⚗️ Alternatif Yakıt & Gaz Yayılımı",
    "🔥 SOLAS II-2 Yangın Yükü & ASET/RSET",
    "🏛️ Klas Kuralları & PDF Rapor Çıktısı",
    "📐 Özel Maliyet FSA & 2D DXF Export"
])

with adv_tabs[0]:
    wc1, wc2 = st.columns([1, 2])
    with wc1:
        wind_area = st.number_input("Yanal Rüzgar Alanı Aw [m²]" if lang_code == "TR" else "Lateral Wind Area Aw [m²]", value=float(round(loa * draft * 1.45, 1)), step=5.0)
        wind_z = st.number_input("Rüzgar Kolu Z [m]" if lang_code == "TR" else "Wind Lever Z [m]", value=float(round(draft * 1.85, 2)), step=0.1)
        wc_res = compute_imo_weather_criterion(loa, beam, draft, displacement, gz_res["gm1"], wind_area, wind_z, lang_code)
        st.metric("Enerji Oranı (b / a)", f"{wc_res['energy_ratio']:.2f}", "UYGUN (>= 1.0)" if wc_res["passed"] else "KRİTİK (< 1.0)")
        st.metric("Statik Rüzgar Yatma Açısı (φ0)", f"{wc_res['phi0_deg']:.1f}°", "Sınır <= 16.0°")
    with wc2:
        st.plotly_chart(wc_res["fig"], use_container_width=True)

with adv_tabs[1]:
    af1, af2, af3 = st.columns(3)
    with af1:
        af_fuel = st.selectbox("Yakıt / Enerji Tipi", ["Metanol (Methanol - CH3OH)", "Amonyak (Ammonia - NH3)", "LNG (Metan - CH4)", "Lityum-İyon Batarya (HF / CO Off-Gas)"])
    with af2:
        af_vol = st.number_input("Mahal Hacmi [m³]", value=120.0, step=10.0)
        af_leak = st.number_input("Sızıntı Debisi [kg/s]", value=0.04, step=0.01, format="%.2f")
    with af3:
        af_ach = st.slider("Mekanik Havalandırma [ACH - Hava Değişimi/saat]", 10, 60, 35)
    af_res = simulate_alternative_fuel_dispersion(af_fuel, af_vol, af_leak, af_ach, lang_code)
    m1, m2, m3 = st.columns(3)
    m1.metric("LEL Oranı (%)", f"%{af_res['lel_ratio_pct']:.1f}", "Güvenli (< %25)" if af_res["is_compliant"] else "Patlama Riski!")
    m2.metric("Tehlikeli Bölge Yarıçapı", f"{af_res['hazard_radius_m']} m")
    m3.metric("Gerekli / Mevcut Debi", f"{af_res['actual_flow_m3_h']:.0f} / {af_res['req_flow_m3_h']:.0f} m³/h")

with adv_tabs[2]:
    fl1, fl2, fl3 = st.columns(3)
    with fl1:
        fl_space = st.selectbox("Mahal Tipi", ["Makine Dairesi (Engine Room)", "Batarya / Hibrit Güç Odası (Battery Room)", "Yaşam Mahalli / Salon (Accommodation)", "Yakıt Hazırlık Odası (Fuel Prep Room)"])
    with fl2:
        fl_area = st.number_input("Mahal Alanı [m²]", value=45.0, step=5.0)
        fl_crew = st.number_input("Mahaldeki Personel Sayısı", value=4, step=1)
    with fl3:
        fl_trunk = st.checkbox("A-60 Dikey Kaçış Bacası Var", value=True)
        fl_mist = st.checkbox("Water Mist Söndürme Var", value=True)
    fl_res = compute_fire_load_and_evacuation(fl_space, fl_area, fl_crew, fl_trunk, fl_mist, lang_code)
    k1, k2, k3 = st.columns(3)
    k1.metric("Yangın Yükü Yoğunluğu", f"{fl_res['fire_load_mj_m2']} MJ/m²", f"Toplam {fl_res['total_fire_load_gj']:.1f} GJ")
    k2.metric("ASET (Güvenli Süre) vs RSET (Kaçış)", f"{fl_res['aset_s']}s / {fl_res['rset_s']}s")
    k3.metric("Tahliye Güvenlik Marjı", f"+{fl_res['safety_margin_s']} sn", "UYGUN" if fl_res["is_safe"] else "YETERSİZ")

with adv_tabs[3]:
    sel_tags = [item["solution"].get("visual_tag", "") for item in selected_solutions_list] if "selected_solutions_list" in locals() else ["double_piping", "escape_trunk"]
    rules_df = get_class_society_rules(class_soc, propulsion, sel_tags, lang_code)
    st.dataframe(rules_df, use_container_width=True, hide_index=True)
    pdf_bytes = build_engineering_approval_pdf(
        project_name, vessel_cat, class_soc, propulsion,
        loa, beam, draft, displacement,
        gz_res, wc_res, fsa_res, rules_df
    )
    if pdf_bytes:
        st.download_button(
            label="📄 Kurumsal Klas Ön-Onay & Mühendislik Raporunu İndir (PDF)" if lang_code == "TR" else "📄 Download Class Pre-Approval Engineering Report (PDF)",
            data=pdf_bytes,
            file_name=f"SafetyByDesign_Report_{project_name.replace(' ', '_')}.pdf",
            mime="application/pdf"
        )

with adv_tabs[4]:
    c1, c2 = st.columns(2)
    with c1:
        labor_mult = st.slider("Tersane İşçilik & Ekipman Maliyet Çarpanı", 0.6, 2.0, 1.0, 0.05)
        mgo_price = st.number_input("Güncel MGO Yakıt Fiyatı [USD / Ton]", value=820.0, step=10.0)
        custom_fsa = compute_custom_fsa_analysis(displacement, selected_solutions_list if "selected_solutions_list" in locals() else [], labor_mult, mgo_price, lang_code)
        st.metric("Özelleştirilmiş CAPEX", f"${custom_fsa['total_capex']:,.0f}")
        st.metric("Özelleştirilmiş Yıllık OPEX", f"${custom_fsa['total_annual_opex']:,.0f} / yıl")
        st.metric("Güncel IMO FSA GCAF", f"${custom_fsa['gcaf_musd']:.2f} M")
    with c2:
        st.info("Seçilen FMEA emniyet donanımlarını (A-60 Kaçış Bacası, Çift Cidarlı Yakıt Borusu, Batarya Odası) gemi en kesitine blok olarak yerleştirip gerçek AutoCAD .DXF dosyası olarak indirebilirsiniz.")
        dxf_out = generate_equipped_midship_dxf(beam, max(draft * 1.9, 3.0), draft, sel_tags)
        if dxf_out:
            st.download_button(
                label="📐 FMEA Donanımlı En Kesit Çizimini İndir (.DXF)",
                data=dxf_out,
                file_name=f"Midship_Safety_Layout_{project_name.replace(' ', '_')}.dxf",
                mime="application/dxf"
            )
