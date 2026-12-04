import numpy as np
import pandas as pd
import plotly.graph_objects as go
import io
import re

try:
    import ezdxf
    HAS_EZDXF = True
except ImportError:
    HAS_EZDXF = False


# ==============================================================================
# 1. GZ DOĞRULTUCU MOMENT EĞRİSİ & IMO 2008 IS CODE ANALİZİ
# ==============================================================================
def compute_gz_curve_and_is_code(loa, beam, draft, displacement, cb, delta_gm_cm, lang_code="TR"):
    """
    0° - 70° yatma açıları arasında Wall-Sided / Prohaska yaklaşımıyla başlangıç (GM0)
    ve FMEA sonrası (GM1) GZ doğrultucu kol eğrilerini hesaplar; Simpson/Trapezoidal
    integrasyonla eğri altı alanları bularak IMO 2008 IS Code kriterlerini denetler.
    """
    depth = max(draft * 1.9, 3.0)
    freeboard = max(0.4, depth - draft)
    deck_edge_angle_deg = np.degrees(np.arctan2(freeboard, beam / 2.0))

    # Başlangıç ve FMEA sonrası metasantr yükseklikleri [m]
    gm0 = max(0.35, 0.085 * beam + 0.12 * (beam / draft - 2.5))
    gm1 = max(0.10, gm0 + (delta_gm_cm / 100.0))

    # BM_T tahmini (Wall-sided terimi için)
    cwp = min(0.92, max(0.55, cb ** 0.65))
    vol = displacement / 1.025
    it_mom = 0.08 * (cwp ** 1.5) * loa * (beam ** 3)
    bm_t = it_mom / vol if vol > 0 else 1.5

    angles_deg = np.linspace(0, 70, 71)
    angles_rad = np.radians(angles_deg)

    def calc_gz_profile(gm_val):
        gz_vals = []
        vanish_deg = min(78.0, max(58.0, 48.0 + 18.0 * (freeboard / draft)))
        for deg, rad in zip(angles_deg, angles_rad):
            if deg == 0 or deg >= vanish_deg:
                gz_vals.append(0.0)
                continue
            effective_tan = np.tan(min(rad, np.radians(deck_edge_angle_deg)))
            gz_raw = np.sin(rad) * (gm_val + 0.5 * bm_t * (effective_tan ** 2))
            if deg > deck_edge_angle_deg:
                ratio = (deg - deck_edge_angle_deg) / (vanish_deg - deck_edge_angle_deg)
                decay = max(0.0, 1.0 - (ratio ** 1.35))
                gz_raw *= decay
            gz_vals.append(max(0.0, float(gz_raw)))
        return np.array(gz_vals)

    gz0 = calc_gz_profile(gm0)
    gz1 = calc_gz_profile(gm1)

    # Eğri altı alan integrasyonu [m.rad]
    area_0_30 = float(np.trapezoid(gz1[:31], angles_rad[:31]))
    area_0_40 = float(np.trapezoid(gz1[:41], angles_rad[:41]))
    area_30_40 = float(np.trapezoid(gz1[30:41], angles_rad[30:41]))
    gz_at_30 = float(gz1[30])
    max_gz = float(np.max(gz1))
    angle_max_gz = float(angles_deg[int(np.argmax(gz1))])

    is_tr = (lang_code == "TR")
    criteria_rows = [
        {
            "Kriter / Criterion": "Area 0° – 30° >= 0.055 m·rad",
            "Hesaplanan / Computed": f"{area_0_30:.4f} m·rad",
            "Sınır / Limit": ">= 0.0550 m·rad",
            "Durum / Status": ("UYGUN" if is_tr else "PASS") if area_0_30 >= 0.055 else ("KRİTİK" if is_tr else "FAIL")
        },
        {
            "Kriter / Criterion": "Area 0° – 40° >= 0.090 m·rad",
            "Hesaplanan / Computed": f"{area_0_40:.4f} m·rad",
            "Sınır / Limit": ">= 0.0900 m·rad",
            "Durum / Status": ("UYGUN" if is_tr else "PASS") if area_0_40 >= 0.090 else ("KRİTİK" if is_tr else "FAIL")
        },
        {
            "Kriter / Criterion": "Area 30° – 40° >= 0.030 m·rad",
            "Hesaplanan / Computed": f"{area_30_40:.4f} m·rad",
            "Sınır / Limit": ">= 0.0300 m·rad",
            "Durum / Status": ("UYGUN" if is_tr else "PASS") if area_30_40 >= 0.030 else ("KRİTİK" if is_tr else "FAIL")
        },
        {
            "Kriter / Criterion": "GZ at 30° >= 0.20 m",
            "Hesaplanan / Computed": f"{gz_at_30:.3f} m",
            "Sınır / Limit": ">= 0.200 m",
            "Durum / Status": ("UYGUN" if is_tr else "PASS") if gz_at_30 >= 0.20 else ("KRİTİK" if is_tr else "FAIL")
        },
        {
            "Kriter / Criterion": "Max GZ Angle >= 25°",
            "Hesaplanan / Computed": f"{angle_max_gz:.1f}° (Max GZ: {max_gz:.2f}m)",
            "Sınır / Limit": ">= 25.0°",
            "Durum / Status": ("UYGUN" if is_tr else "PASS") if angle_max_gz >= 25.0 else ("KRİTİK" if is_tr else "FAIL")
        },
        {
            "Kriter / Criterion": "Initial GM0 >= 0.15 m",
            "Hesaplanan / Computed": f"{gm1:.3f} m",
            "Sınır / Limit": ">= 0.150 m",
            "Durum / Status": ("UYGUN" if is_tr else "PASS") if gm1 >= 0.15 else ("KRİTİK" if is_tr else "FAIL")
        }
    ]

    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=angles_deg, y=gz0, mode="lines",
        name="Başlangıç GZ Eğrisi (FMEA Öncesi)" if is_tr else "Initial GZ Curve (Pre-FMEA)",
        line=dict(color="#64748B", width=2.5, dash="dash")
    ))
    fig.add_trace(go.Scatter(
        x=angles_deg, y=gz1, mode="lines",
        name="Nihai GZ Eğrisi (FMEA Sonrası)" if is_tr else "Final GZ Curve (Post-FMEA)",
        line=dict(color="#1E3A8A", width=3.5),
        fill="tozeroy", fillcolor="rgba(30, 58, 138, 0.12)"
    ))
    fig.add_hline(y=0.20, line_dash="dot", line_color="#DC2626",
                  annotation_text="IMO IS Code Min GZ @ 30° (0.20m)")
    fig.add_vline(x=deck_edge_angle_deg, line_dash="dot", line_color="#D97706",
                  annotation_text=f"{'Güverte Kenarı Batma' if is_tr else 'Deck Edge Immersion'} ({deck_edge_angle_deg:.1f}°)")

    fig.update_layout(
        title="GZ Doğrultucu Moment Kolu Eğrisi & IMO 2008 IS Code Analizi" if is_tr else "GZ Righting Lever Curve & IMO 2008 IS Code Analysis",
        xaxis=dict(title="Yatma Açısı (Heel Angle) [°]", range=[0, 70], dtick=10),
        yaxis=dict(title="Doğrultucu Kol (GZ) [m]"),
        height=390,
        margin=dict(l=20, r=20, t=45, b=20)
    )

    return {
        "fig": fig,
        "criteria_df": pd.DataFrame(criteria_rows),
        "gm0": gm0,
        "gm1": gm1,
        "max_gz": max_gz,
        "angle_max_gz": angle_max_gz,
        "area_0_30": area_0_30,
        "area_0_40": area_0_40,
        "all_passed": all(r["Durum / Status"] in ["UYGUN", "PASS"] for r in criteria_rows)
    }


# ==============================================================================
# 2. HASARLI STABİLİTE & KOMPARTIMAN SU ALMA SİMÜLASYONU (SOLAS CH. II-1)
# ==============================================================================
def simulate_compartment_flooding(loa, beam, draft, displacement, cb, compartment_choice, permeability=0.85, lang_code="TR"):
    """
    Kayıp Sephiye (Lost Buoyancy) yöntemiyle seçilen su geçirmez kompartımanın yaralanması
    durumunda paralel batma (ΔT), trim değişimi, hasarlı su çekimi ve güverte kenarı batma
    riskini (SOLAS Ch. II-1 / ICLL) hesaplar.
    """
    rho_sw = 1.025
    depth = max(draft * 1.9, 3.0)
    cwp = min(0.92, max(0.55, cb ** 0.65))
    awp = cwp * loa * beam

    comp_specs = {
        "forepeak": {"len_ratio": 0.12, "lcg_ratio": 0.42, "beam_factor": 0.45, "perm": 0.95},
        "engine_room": {"len_ratio": 0.22, "lcg_ratio": -0.24, "beam_factor": 0.85, "perm": 0.85},
        "cargo_mid": {"len_ratio": 0.26, "lcg_ratio": 0.05, "beam_factor": 0.92, "perm": 0.70},
        "aft_steering": {"len_ratio": 0.10, "lcg_ratio": -0.43, "beam_factor": 0.55, "perm": 0.85}
    }
    spec = comp_specs.get(compartment_choice, comp_specs["engine_room"])
    perm = spec["perm"]

    comp_len = loa * spec["len_ratio"]
    comp_beam = beam * spec["beam_factor"]
    lcg_flood = loa * spec["lcg_ratio"]

    lost_vol = comp_len * comp_beam * draft * cb * perm
    lost_awp = comp_len * comp_beam * perm
    intact_awp = max(10.0, awp - lost_awp)

    parallel_sinkage_m = lost_vol / intact_awp
    new_mean_draft = draft + parallel_sinkage_m

    vol_total = displacement / rho_sw
    cil = 0.075 * (cwp ** 2)
    il_moment = cil * (loa ** 3) * beam
    bm_l = il_moment / vol_total if vol_total > 0 else loa
    gm_l = max(loa * 0.7, bm_l - 0.3 * depth)
    mct_1cm = (displacement * gm_l) / (100.0 * loa) if loa > 0 else 1.0

    flood_weight_ton = lost_vol * rho_sw
    trim_cm = (flood_weight_ton * abs(lcg_flood)) / mct_1cm if mct_1cm > 0 else 0.0
    trim_m = trim_cm / 100.0

    if lcg_flood >= 0:
        draft_fwd = new_mean_draft + 0.5 * trim_m
        draft_aft = new_mean_draft - 0.5 * trim_m
    else:
        draft_fwd = new_mean_draft - 0.5 * trim_m
        draft_aft = new_mean_draft + 0.5 * trim_m

    max_damaged_draft = max(draft_fwd, draft_aft)
    remaining_freeboard = depth - max_damaged_draft
    is_safe = remaining_freeboard > 0.30

    return {
        "flooded_ton": flood_weight_ton,
        "sinkage_cm": parallel_sinkage_m * 100.0,
        "trim_m": trim_m,
        "trim_dir": ("Başlı Trim (By Head)" if lcg_flood >= 0 else "Kıçlı Trim (By Stern)") if lang_code == "TR" else ("Trim by Head" if lcg_flood >= 0 else "Trim by Stern"),
        "draft_fwd": draft_fwd,
        "draft_aft": draft_aft,
        "remaining_freeboard": remaining_freeboard,
        "is_safe": is_safe
    }


# ==============================================================================
# 3. CAPEX / OPEX MALİYET-FAYDA & IMO FSA (NCAF) HESAPLAYICISI
# ==============================================================================
def compute_fsa_cost_benefit_analysis(displacement, solutions_data, lang_code="TR"):
    """
    Seçilen FMEA güvenlik önlemlerinin tahmini tersane yatırım maliyetini (CAPEX - USD),
    ek ağırlık kaynaklı yıllık yakıt tüketim farkını (OPEX - USD/yıl) ve IMO FSA
    (Formal Safety Assessment) maliyet-etkinlik endeksini hesaplar.
    """
    cost_lookup = {
        "double_piping": {"capex_usd": 28000, "opex_maint_usd": 1200, "pll_averted": 0.018},
        "water_mist": {"capex_usd": 14500, "opex_maint_usd": 900, "pll_averted": 0.012},
        "escape_trunk": {"capex_usd": 19000, "opex_maint_usd": 400, "pll_averted": 0.025},
        "battery_exhaust": {"capex_usd": 36000, "opex_maint_usd": 1500, "pll_averted": 0.022},
        "igs_unit": {"capex_usd": 65000, "opex_maint_usd": 3200, "pll_averted": 0.030},
        "citadel": {"capex_usd": 85000, "opex_maint_usd": 1800, "pll_averted": 0.028},
        "anti_heeling": {"capex_usd": 42000, "opex_maint_usd": 2100, "pll_averted": 0.015},
        "split_bus": {"capex_usd": 34000, "opex_maint_usd": 1400, "pll_averted": 0.020}
    }

    rows = []
    total_capex = 0.0
    total_annual_opex = 0.0
    total_pll_averted = 0.0

    base_fuel_cost_yr = max(45000.0, displacement * 38.0)

    for item in solutions_data:
        sol = item["solution"]
        tag = sol.get("visual_tag", "double_piping")
        ref = cost_lookup.get(tag, {"capex_usd": 20000, "opex_maint_usd": 1000, "pll_averted": 0.015})

        scale = min(3.5, max(0.65, (displacement / 1500.0) ** 0.25))
        capex = round(ref["capex_usd"] * scale, -2)

        w_ton = sol["weight_kg"] / 1000.0
        fuel_penalty_usd = base_fuel_cost_yr * ((2.0 / 3.0) * (w_ton / max(10.0, displacement)))
        annual_opex = round(ref["opex_maint_usd"] * scale + fuel_penalty_usd, 1)

        total_capex += capex
        total_annual_opex += annual_opex
        total_pll_averted += ref["pll_averted"]

        rows.append({
            "Çözüm / Mitigation": sol["name"][:46] + ("..." if len(sol["name"]) > 46 else ""),
            "CAPEX (USD)": f"${capex:,.0f}",
            "Yıllık OPEX + Yakıt (USD/yıl)": f"${annual_opex:,.0f}",
            "Risk Azalımı (%)": f"-%{item['reduction']}",
            "Önlenen Can Kaybı (PLL)": f"{ref['pll_averted']:.3f}"
        })

    lifecycle_cost = total_capex + (20.0 * total_annual_opex)
    gcaf_musd = (lifecycle_cost / total_pll_averted) / 1e6 if total_pll_averted > 0 else 0.0
    is_alarp_feasible = gcaf_musd <= 3.5

    return {
        "df": pd.DataFrame(rows),
        "total_capex": total_capex,
        "total_annual_opex": total_annual_opex,
        "gcaf_musd": gcaf_musd,
        "is_alarp": is_alarp_feasible
    }


# ==============================================================================
# 4. AKILLI SERBEST METİN TASARIM & KÖK NEDEN EŞLEŞTİRME MOTORU (NLP)
# ==============================================================================
def smart_match_design_notes(design_notes, df_all, lang_code="TR"):
    """
    Mühendisin serbest metin olarak yazdığı tasarım notunu analiz ederek hem anahtar
    kavramları hem de veri tabanındaki en benzer kaza vakalarını puanlayarak döndürür.
    """
    if not design_notes or not design_notes.strip():
        return {"detected_tags": [], "matched_df": pd.DataFrame(), "recommendations": []}

    text_low = design_notes.lower()
    concept_rules = [
        (["batarya", "battery", "lityum", "lithium", "hibrit", "hybrid", "elektrik", "electric"],
         "Batarya & Hibrit Tahrik Sistemi",
         "Lityum-iyon batarya hücresi aşırı ısınması ve zehirli gaz tahliye yetersizliği",
         "A-60 yangın bölmesi, bağımsız HF gaz tahliye bacası ve termal kaçak erken uyarı sensörü zorunlu tutulmalıdır."),
        (["yakıt", "fuel", "egzoz", "exhaust", "mazot", "diesel", "makine", "engine", "lng", "metanol", "methanol"],
         "Yüksek Basınçlı Yakıt & Sıcak Yüzey",
         "Yüksek basınçlı yakıt borusu yırtılması ve sıcak egzoz manifoldu teması",
         "SOLAS II-2 uyarınca çift cidarlı (double-walled) yakıt borulaması ve sıcak egzoz manifoldu üzerinde A-60 izolasyon ceketi uygulanmalıdır."),
        (["kızıldeniz", "red sea", "karadeniz", "black sea", "savaş", "war", "çatışma", "conflict", "füze", "korsan", "piracy"],
         "Çatışma / Yüksek Güvenlik Riski Bölgesi",
         "Çatışma bölgesi seyri ve yetersiz su geçirmez bölmeleme / Citadel koruması",
         "Zırhlı/balistik Citadel güvenli odası, su hattı altı ekstra su geçirmez bölmeleme ve yedekli AIS/seyrüsefer altyapısı eklenmelidir."),
        (["üst yapı", "superstructure", "konteyner", "container", "yalpa", "roll", "stabilite", "stability", "gm", "fırtına", "storm"],
         "Stabilite & Ağırlık Merkezi Hassasiyeti",
         "Yetersiz GM (Metasantr Yüksekliği) ve yüksek konteyner istif ağırlık merkezi",
         "Otomatik anti-heeling balast sistemi ve gerçek zamanlı GM/parametrik yalpa takip yazılımı entegre edilmelidir."),
        (["kaçış", "escape", "duman", "smoke", "tahliye", "evacuation", "yolcu", "passenger"],
         "Acil Kaçış & Duman Tahliyesi",
         "Tek kaçış rotasının yangınla kapanması / Dikey kaçış şaftı eksikliği",
         "Makine dairesinden doğrudan açık güverteye çıkan A-60 izolasyonlu 600x600 mm dikey kaçış bacası (escape trunk) planlanmalıdır."),
        (["blackout", "karartma", "jeneratör", "generator", "dümen", "steering", "dp", "bara", "bus"],
         "Elektrik Sürekliliği & Blackout Riski",
         "Ana elektrik dağıtım barasında kesici açması ve acil durum jeneratörü gecikmesi",
         "Bölünmüş bara (Split-Bus) mimarisi ve dümen makinesi için kesintisiz UPS/batarya yedeklemesi tasarlanmalıdır.")
    ]

    detected_tags = []
    target_root_causes = []
    recommendations = []

    for keywords, tag_tr, rc_match, rec_tr in concept_rules:
        if any(kw in text_low for kw in keywords):
            detected_tags.append(tag_tr)
            target_root_causes.append(rc_match)
            recommendations.append(rec_tr)

    tokens = set(re.findall(r"\w{3,}", text_low))
    scores = []
    for _, row in df_all.iterrows():
        row_blob = f"{row['vessel_category']} {row['propulsion']} {row['incident_type']} {row['root_cause']} {row['summary_report']}".lower()
        row_tokens = set(re.findall(r"\w{3,}", row_blob))
        overlap = len(tokens.intersection(row_tokens))
        if row["root_cause"] in target_root_causes:
            overlap += 5
        scores.append(overlap)

    df_scored = df_all.copy()
    df_scored["_match_score"] = scores
    matched_df = df_scored[df_scored["_match_score"] > 0].sort_values(by="_match_score", ascending=False).head(8)

    return {
        "detected_tags": detected_tags,
        "matched_df": matched_df.drop(columns=["_match_score"], errors="ignore"),
        "recommendations": recommendations
    }


# ==============================================================================
# 5. GERÇEK AUTOCAD (.DXF) EN KESİT OKUYUCU VE 3D ÖNİZLEME MOTORU
# ==============================================================================
def parse_dxf_to_3d_plotly(file_bytes, filename, lang_code="TR"):
    """
    Kullanıcının yüklediği AutoCAD .dxf dosyasındaki LINE, LWPOLYLINE, POLYLINE ve
    CIRCLE/ARC geometrilerini okuyarak interaktif 3D/2D teknik çizim önizlemesi üretir.
    """
    is_tr = (lang_code == "TR")
    if not HAS_EZDXF:
        return None, ("`ezdxf` kütüphanesi yüklü değil. Terminalde `pip install ezdxf` çalıştırın."
                      if is_tr else "`ezdxf` library is not installed. Run `pip install ezdxf` in terminal.")

    try:
        text_stream = io.StringIO(file_bytes.decode("utf-8", errors="ignore"))
        doc = ezdxf.read(text_stream)
        msp = doc.modelspace()

        fig = go.Figure()
        entity_count = 0

        for entity in msp:
            etype = entity.dxftype()
            if etype == "LINE":
                s, e = entity.dxf.start, entity.dxf.end
                fig.add_trace(go.Scatter3d(
                    x=[s.x, e.x], y=[s.y, e.y], z=[s.z, e.z],
                    mode="lines", line=dict(color="#1E3A8A", width=3),
                    showlegend=False
                ))
                entity_count += 1
            elif etype in ["LWPOLYLINE", "POLYLINE"]:
                pts = list(entity.get_points()) if etype == "LWPOLYLINE" else [v.dxf.location for v in entity.vertices]
                if len(pts) >= 2:
                    xs = [p[0] for p in pts]
                    ys = [p[1] for p in pts]
                    zs = [p[2] if len(p) > 2 else 0.0 for p in pts]
                    if getattr(entity, "closed", False):
                        xs.append(xs[0])
                        ys.append(ys[0])
                        zs.append(zs[0])
                    fig.add_trace(go.Scatter3d(
                        x=xs, y=ys, z=zs,
                        mode="lines", line=dict(color="#0F766E", width=3.5),
                        showlegend=False
                    ))
                    entity_count += 1
            elif etype == "CIRCLE":
                c = entity.dxf.center
                r = entity.dxf.radius
                theta = np.linspace(0, 2 * np.pi, 36)
                fig.add_trace(go.Scatter3d(
                    x=c.x + r * np.cos(theta),
                    y=c.y + r * np.sin(theta),
                    z=np.full_like(theta, c.z),
                    mode="lines", line=dict(color="#DC2626", width=2.5),
                    showlegend=False
                ))
                entity_count += 1

            if entity_count >= 400:
                break

        if entity_count == 0:
            return None, ("DXF dosyasında çizilebilir LINE/POLYLINE/CIRCLE objesi bulunamadı."
                          if is_tr else "No drawable LINE/POLYLINE/CIRCLE entities found in DXF file.")

        fig.update_layout(
            title=f"AutoCAD DXF 3D Görünüm: {filename} ({entity_count} obje)",
            scene=dict(
                xaxis=dict(title="X"),
                yaxis=dict(title="Y"),
                zaxis=dict(title="Z"),
                aspectmode="data"
            ),
            height=450,
            margin=dict(l=0, r=0, b=0, t=40)
        )
        return fig, None
    except Exception as ex:
        return None, f"DXF okuma hatası / Parse error: {ex}"