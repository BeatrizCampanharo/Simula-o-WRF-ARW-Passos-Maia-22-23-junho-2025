# -*- coding: utf-8 -*-
"""Gera todos os artefatos GitHub-ready + PPTX 10 slides para Rio Bonito do Iguaçu (07/11/2025) e Passos Maia (22-23/06/2025)."""

import csv
import json
import pathlib
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

BASE_ROOT = pathlib.Path(r"C:\Users\claud\OneDrive\Desktop\anti gravity")

CASES = [
    {
        "dir_name": "Tarefa_Meso_RioBonito_07nov2025",
        "slug": "riobonito_07nov2025",
        "nome": "Rio Bonito do Iguaçu – PR",
        "data_lbl": "07/11/2025",
        "obs_resumo": "Tornado F4 (~17:30 BRT / 20:30 UTC, ventos estimados entre 333 e 418 km/h, ~90% da área urbana atingida)",
        "alvo_lbl": "20:30 UTC (17:30 BRT)",
        "erro_fase_pos": "Atraso de ~3,5 h no pico convectivo máximo (00:00 UTC) e deslocamento de 58,9–66,6 km ao norte-noroeste da sede municipal (115,4 km no horário-alvo 20:30 UTC).",
    },
    {
        "dir_name": "Tarefa_Meso_PassosMaia_23jun2025",
        "slug": "passosmaia_23jun2025",
        "nome": "Passos Maia – SC",
        "data_lbl": "22–23/06/2025",
        "obs_resumo": "Tornado na madrugada de 23/06/2025 (~00:48–00:54 BRT / 03:45 UTC no radar de Chapecó, danos em área rural e assentamentos)",
        "alvo_lbl": "03:45 UTC (00:45 BRT)",
        "erro_fase_pos": "Excelente acerto espacial às 03:45 UTC (68,76 dBZ a apenas 19,7 km de Passos Maia), com pico de intensidade 2h15min antes (01:30 UTC, 82,08 dBZ a 84,0 km a oeste).",
    },
]

GITIGNORE = """# Arquivos grandes / brutos de simulação WRF e WPS (não versionar)
wrfout_*
wrfrst_*
wrfbdy_*
wrfinput_*
met_em*
geo_em*
FILE:*
PL:*
SFC:*
ERA5:*

# Reanálise e arquivos compactados
*.grib
*.grib2
*.nc
*.tar
*.tar.gz
*.zip
*.vts

# Logs de execução WRF/MPI
rsl.out.*
rsl.error.*
wrf.log
real.log

# Ambientes e temporários Python/Jupyter
__pycache__/
*.pyc
.ipynb_checkpoints/
.DS_Store
Thumbs.db
"""

C_BG = RGBColor(11, 19, 43)
C_CARD_BG = RGBColor(19, 30, 58)
C_CARD_DARK = RGBColor(15, 23, 42)
C_CARD_BORDER = RGBColor(46, 64, 102)
C_WHITE = RGBColor(248, 250, 252)
C_MUTED = RGBColor(148, 163, 184)
C_CYAN = RGBColor(56, 189, 248)
C_AMBER = RGBColor(251, 191, 36)
C_EMERALD = RGBColor(52, 211, 153)
C_ROSE = RGBColor(248, 113, 113)


def fmt_br(val, dec=1):
    return f"{float(val):.{dec}f}".replace(".", ",")


def set_bg(slide):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg.fill.solid(); bg.fill.fore_color.rgb = C_BG; bg.line.fill.background()


def add_card(slide, l, t, w, h, bg=C_CARD_BG):
    c = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
    c.adjustments[0] = 0.03; c.fill.solid(); c.fill.fore_color.rgb = bg
    c.line.color.rgb = C_CARD_BORDER; c.line.width = Pt(1.1)


def add_header(slide, caso_nome, titulo, subtitulo, tempo_txt, num):
    tb_top = slide.shapes.add_textbox(Inches(0.65), Inches(0.22), Inches(8.8), Inches(0.30))
    p = tb_top.text_frame.paragraphs[0]
    p.text = f"UFSC  •  FSC7116 METEOROLOGIA DE MESOESCALA  •  SEMINÁRIO FINAL (PARTE 2: WRF — {caso_nome.upper()})"
    p.font.size = Pt(9.0); p.font.bold = True; p.font.color.rgb = C_CYAN

    badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.95), Inches(0.20), Inches(2.73), Inches(0.36))
    badge.adjustments[0] = 0.2; badge.fill.solid(); badge.fill.fore_color.rgb = RGBColor(30, 41, 59)
    badge.line.color.rgb = C_AMBER; badge.line.width = Pt(1.0)
    pb = badge.text_frame.paragraphs[0]
    pb.text = f"{tempo_txt}  |  Slide {num}/10"; pb.alignment = PP_ALIGN.CENTER
    pb.font.size = Pt(9.5); pb.font.bold = True; pb.font.color.rgb = C_AMBER

    tb_t = slide.shapes.add_textbox(Inches(0.65), Inches(0.52), Inches(12.0), Inches(0.48))
    tf_t = tb_t.text_frame; tf_t.word_wrap = True
    pt = tf_t.paragraphs[0]; pt.text = titulo; pt.font.size = Pt(19.5); pt.font.bold = True; pt.font.color.rgb = C_WHITE

    tb_s = slide.shapes.add_textbox(Inches(0.65), Inches(1.00), Inches(12.0), Inches(0.34))
    tf_s = tb_s.text_frame; tf_s.word_wrap = True
    ps = tf_s.paragraphs[0]; ps.text = subtitulo; ps.font.size = Pt(11.5); ps.font.color.rgb = C_MUTED


def add_footer(slide, cfg):
    tb = slide.shapes.add_textbox(Inches(0.65), Inches(7.12), Inches(12.0), Inches(0.28))
    p = tb.text_frame.paragraphs[0]
    p.text = f"{cfg['nome']} ({cfg['data_lbl']})  •  WRF-ARW V4.6.0 (18 / 6 / 2 km)  •  Milbrandt-Yau 2 momentos"
    p.font.size = Pt(9.0); p.font.color.rgb = C_MUTED


def add_bullets(slide, l, t, w, h, items, font_size=12.0, space_after=7):
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    for idx, (lead, body) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        r1 = p.add_run(); r1.text = f"▸ {lead} "; r1.font.size = Pt(font_size); r1.font.bold = True; r1.font.color.rgb = C_CYAN
        r2 = p.add_run(); r2.text = body; r2.font.size = Pt(font_size); r2.font.color.rgb = C_WHITE


def add_picture_fit(slide, img_path, left, top, max_w, max_h):
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / ih
    w, h = max_w, max_w / ratio
    if h > max_h:
        h = max_h; w = max_h * ratio
    slide.shapes.add_picture(str(img_path), Inches(left + (max_w - w)/2), Inches(top + (max_h - h)/2), width=Inches(w), height=Inches(h))


def build_pptx(cfg, base_dir, wrf, tab):
    tab_by_var = {r["variavel"]: r for r in tab}
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # S1
    s1 = prs.slides.add_slide(blank); set_bg(s1)
    add_header(s1, cfg["nome"], f"Simulação WRF-ARW 3D — {cfg['nome']} ({cfg['data_lbl']})",
               "Convecção explícita (2 km), microfísica de 2 momentos (Milbrandt-Yau) e hidrometeoros 3D", "00–02 min", 1)
    add_card(s1, 0.65, 1.50, 7.35, 3.65)
    add_bullets(s1, 0.88, 1.70, 6.9, 3.25, [
        ("Evento observado:", cfg["obs_resumo"]),
        ("Alvo e janela:", f"{cfg['nome']} ({fmt_br(wrf['city_lat'],3)}°, {fmt_br(wrf['city_lon'],3)}°) • {wrf['inicio_utc']} → {wrf['fim_utc']} UTC (24 h)."),
        ("Modelo / Entrada:", "WRF-ARW V4.6.0 (16 núcleos MPI, VLab/UFSC) • ERA5 (NSF NCAR, 3 h) • SUCCESS COMPLETE WRF."),
        ("Microfísica:", "Milbrandt-Yau 2 momentos (mp_physics = 9) separando QGRAUP e QHAIL + HAILCAST."),
        ("Pico simulado (d03):", f"{wrf['it_pico']} UTC — REFL_10CM = {fmt_br(wrf['refl_max_pico_dbz'],2)} dBZ e W = {fmt_br(wrf['w_max_stag_ms'],2)} m/s."),
    ], font_size=12.4, space_after=9)
    kpis = [
        ("REFL_10CM Pico", f"{fmt_br(wrf['refl_max_pico_dbz'],1)} dBZ", f"Alvo: {fmt_br(wrf['refl_max_alvo_dbz'],1)} dBZ ({fmt_br(wrf['refl_max_alvo_dist_city_km'],1)} km)", C_ROSE),
        ("Ascendente Máx (W)", f"{fmt_br(wrf['w_max_stag_ms'],1)} m/s", f"a {fmt_br(wrf['w_max_pico_dist_city_km'],1)} km da cidade", C_CYAN),
        ("HAILCAST Solo (d03)", f"{fmt_br(wrf['hail_max_d03_mm'],2)} mm", f"Cidade: {fmt_br(wrf['hail_max_city_mm'],2)} mm", C_AMBER),
        ("SLW Máxima (d03)", f"{fmt_br(tab_by_var['SLW']['max_g_kg'],2)} g/kg", f"z={fmt_br(tab_by_var['SLW']['altura_km'],2)} km ({fmt_br(tab_by_var['SLW']['temperatura_C'])} °C)", C_EMERALD),
    ]
    for idx, (lbl, val, sub, col) in enumerate(kpis):
        x, y = 8.20 + (idx % 2) * 2.28, 1.50 + (idx // 2) * 1.90
        add_card(s1, x, y, 2.16, 1.75, bg=C_CARD_DARK)
        tb = s1.shapes.add_textbox(Inches(x + 0.12), Inches(y + 0.16), Inches(1.92), Inches(1.45))
        tf = tb.text_frame; tf.word_wrap = True
        p1 = tf.paragraphs[0]; p1.text = lbl; p1.font.size = Pt(10); p1.font.color.rgb = C_MUTED
        p2 = tf.add_paragraph(); p2.text = val; p2.font.size = Pt(21); p2.font.bold = True; p2.font.color.rgb = col
        p3 = tf.add_paragraph(); p3.text = sub; p3.font.size = Pt(9.5); p3.font.color.rgb = C_WHITE
    add_card(s1, 0.65, 5.35, 12.03, 1.55, bg=C_CARD_DARK)
    add_bullets(s1, 0.88, 5.52, 11.6, 1.25, [
        ("Objetivo científico:", "Diagnosticar a distribuição 3D de nuvem, chuva, gelo, neve, graupel, granizo e SLW (z = (PH+PHB)/9,81) e comparar com o episódio severo real."),
        ("Reprodutibilidade:", "Namelists versionadas, RELATORIO_RODADA.md, figuras 2D/3D, exploradores Plotly e página GitHub Pages."),
    ], font_size=12.0, space_after=8)
    add_footer(s1, cfg)

    # S2
    s2 = prs.slides.add_slide(blank); set_bg(s2)
    add_header(s2, cfg["nome"], "O Caso Severo e Contexto de Mesoescala", f"Observação real ({cfg['alvo_lbl']}) e recorte regional", "02–04 min", 2)
    add_card(s2, 0.65, 1.48, 5.45, 5.45)
    add_bullets(s2, 0.88, 1.68, 5.0, 5.05, [
        ("Evento observado:", cfg["obs_resumo"]),
        ("Alvo temporal:", f"{cfg['alvo_lbl']} (índice simulado mais próximo: {wrf['it_alvo']} UTC)."),
        ("Isoterma de 0 °C:", f"No pico ({wrf['it_pico']} UTC): {fmt_br(wrf['isoterma_0C_city_pico_km'],2)} km sobre a cidade e {fmt_br(wrf['isoterma_0C_pico_nucleo_km'],2)} km no núcleo de W máx."),
        ("Refletividade no alvo:", f"REFL_10CM = {fmt_br(wrf['refl_max_alvo_dbz'],2)} dBZ a {fmt_br(wrf['refl_max_alvo_dist_city_km'],1)} km da sede."),
        ("Pico no d03:", f"{fmt_br(wrf['refl_max_pico_dbz'],2)} dBZ às {wrf['it_pico']} UTC a {fmt_br(wrf['refl_max_pico_dist_city_km'],1)} km."),
    ], font_size=12.0, space_after=9)
    add_card(s2, 6.28, 1.48, 6.40, 5.45, bg=C_CARD_DARK)
    add_picture_fit(s2, base_dir / "figuras/dominios.png", 6.40, 1.58, 6.16, 5.25)
    add_footer(s2, cfg)

    # S3
    s3 = prs.slides.add_slide(blank); set_bg(s3)
    add_header(s3, cfg["nome"], "Grade e Domínios Aninhados (WPS)", "Projeção Lambert 1:3 (18 / 6 / 2 km) e 45 níveis verticais até 50 hPa", "04–06 min", 3)
    add_card(s3, 0.65, 1.48, 6.25, 5.45)
    add_bullets(s3, 0.88, 1.68, 5.8, 5.05, [
        ("d01 (18 km):", "58 × 58 pontos (~1.026 × 1.026 km), forçante sinótica ERA5 a cada 3 h (saídas de 60 min)."),
        ("d02 (6 km):", "79 × 79 pontos (~468 × 468 km), transição mesoescala (saídas de 30 min)."),
        ("d03 (2 km):", "97 × 97 pontos (~192 × 192 km), convecção explícita centrada na cidade com folga de 96 km até a borda (97 saídas de 15 min)."),
        ("Estrutura vertical:", "45 níveis η até 50 hPa; 38 níveis de entrada e 4 camadas de solo do ERA5."),
    ], font_size=12.0, space_after=10)
    add_card(s3, 7.08, 1.48, 5.60, 5.45, bg=C_CARD_DARK)
    add_picture_fit(s3, base_dir / "figuras/dominios.png", 7.18, 1.58, 5.40, 5.25)
    add_footer(s3, cfg)

    # S4
    s4 = prs.slides.add_slide(blank); set_bg(s4)
    add_header(s4, cfg["nome"], "Configuração Física Justificada e Evolução no d03", "Esquema Milbrandt-Yau (mp=9), cumulus desligado em d02/d03 e série temporal", "06–08 min", 4)
    add_card(s4, 0.65, 1.48, 5.55, 5.45)
    add_bullets(s4, 0.86, 1.66, 5.15, 5.10, [
        ("Microfísica (mp_physics = 9):", "Milbrandt-Yau 2 momentos; separa QGRAUP e QHAIL."),
        ("Cumulus (cu_physics = 3, 0, 0):", "Grell-Freitas apenas no d01 (18 km); desligado em d02/d03."),
        ("CLP / Superfície / Radiação:", "YSU (1), MM5 (1), Noah LSM (2) e RRTMG LW/SW (4/4, icloud = 1)."),
        ("Diagnósticos e CFL:", "do_radar_ref = 1, hailcast_opt = 0,0,1, passo adaptativo (target_cfl = 1.2)."),
    ], font_size=11.8, space_after=9)
    add_card(s4, 6.36, 1.48, 6.32, 5.45, bg=C_CARD_DARK)
    add_picture_fit(s4, base_dir / "figuras/serie_temporal.png", 6.46, 1.65, 6.12, 5.10)
    add_footer(s4, cfg)

    # S5
    s5 = prs.slides.add_slide(blank); set_bg(s5)
    add_header(s5, cfg["nome"], f"Visualização 3D dos 7 Hidrometeoros ({wrf['it_pico']} UTC)",
               "Altura geopotencial real z = (PH+PHB)/9,81, exagero vertical 3×, mesmo ponto de vista e cores fixas", "08–11 min", 5)
    add_card(s5, 0.65, 1.48, 5.95, 5.45, bg=C_CARD_DARK)
    add_picture_fit(s5, base_dir / "figuras/3d_todos.png", 0.75, 1.56, 5.75, 5.28)
    minis = [("figuras/3d_QCLOUD.png","QCLOUD ≥ 0,10"),("figuras/3d_QRAIN.png","QRAIN ≥ 0,50"),("figuras/3d_QICE.png","QICE ≥ 0,05"),
             ("figuras/3d_QSNOW.png","QSNOW ≥ 0,10"),("figuras/3d_QGRAUP.png","QGRAUP ≥ 0,50"),("figuras/3d_QHAIL.png","QHAIL ≥ 0,10"),("figuras/3d_SLW.png","SLW ≥ 0,20")]
    for idx, (relp, cap) in enumerate(minis):
        cx, cy = 6.78 + (idx % 2) * 2.98, 1.48 + (idx // 2) * 1.38
        add_card(s5, cx, cy, 2.88, 1.30, bg=C_CARD_DARK)
        add_picture_fit(s5, base_dir / relp, cx + 0.06, cy + 0.05, 1.65, 1.20)
        tb = s5.shapes.add_textbox(Inches(cx + 1.74), Inches(cy + 0.30), Inches(1.08), Inches(0.80))
        p = tb.text_frame.paragraphs[0]; p.text = cap; p.font.size = Pt(9.5); p.font.bold = True; p.font.color.rgb = C_CYAN
    add_footer(s5, cfg)

    # S6
    s6 = prs.slides.add_slide(blank); set_bg(s6)
    add_header(s6, cfg["nome"], "Corte Vertical pela Célula Vigorosa e Tabela de Máximos",
               f"Pico {wrf['it_pico']} UTC | W máx = {fmt_br(wrf['w_max_pico_ms'],2)} m/s em ({fmt_br(wrf['w_max_pico_lat'],2)}°, {fmt_br(wrf['w_max_pico_lon'],2)}°)", "11–13 min", 6)
    add_card(s6, 0.65, 1.48, 6.75, 5.45, bg=C_CARD_DARK)
    add_picture_fit(s6, base_dir / "figuras/corte_vertical.png", 0.74, 1.58, 6.57, 5.25)
    add_card(s6, 7.55, 1.48, 5.13, 5.45)
    tbl = s6.shapes.add_table(8, 5, Inches(7.68), Inches(1.65), Inches(4.87), Inches(3.85)).table
    for ci, w_in in enumerate([1.45, 0.95, 0.82, 0.85, 0.80]):
        tbl.columns[ci].width = Inches(w_in)
    for ci, h in enumerate(["Espécie", "Máx (g/kg)", "z (km)", "T (°C)", "Limiar"]):
        cell = tbl.cell(0, ci); cell.fill.solid(); cell.fill.fore_color.rgb = RGBColor(30, 41, 59)
        p = cell.text_frame.paragraphs[0]; p.text = h; p.font.size = Pt(9.5); p.font.bold = True; p.font.color.rgb = C_CYAN
    for ri, row in enumerate(tab, start=1):
        for ci, v in enumerate([row["variavel"], fmt_br(row["max_g_kg"],3), fmt_br(row["altura_km"],2), fmt_br(row["temperatura_C"],1), fmt_br(row["limiar_g_kg"],2)]):
            cell = tbl.cell(ri, ci); cell.fill.solid(); cell.fill.fore_color.rgb = C_CARD_DARK if ri % 2 else C_CARD_BG
            p = cell.text_frame.paragraphs[0]; p.text = v; p.font.size = Pt(9.5); p.font.bold = (ci in (0, 1))
            p.font.color.rgb = C_AMBER if ci == 1 else C_WHITE
    add_bullets(s6, 7.68, 5.62, 4.88, 1.20, [
        ("Isotermas no núcleo:", f"0 °C: {fmt_br(wrf['isoterma_0C_pico_nucleo_km'],2)} km | -20 °C: {fmt_br(wrf['isoterma_m20C_pico_nucleo_km'],2)} km | -40 °C: {fmt_br(wrf['isoterma_m40C_pico_nucleo_km'],2)} km."),
    ], font_size=10.5, space_after=4)
    add_footer(s6, cfg)

    # S7
    s7 = prs.slides.add_slide(blank); set_bg(s7)
    add_header(s7, cfg["nome"], "Refletividade Composta (REFL_10CM): Horário Alvo vs Pico",
               f"Comparação entre {wrf['it_alvo']} UTC ({fmt_br(wrf['refl_max_alvo_dbz'],1)} dBZ) e {wrf['it_pico']} UTC ({fmt_br(wrf['refl_max_pico_dbz'],1)} dBZ)", "13–15 min", 7)
    add_card(s7, 0.65, 1.48, 12.03, 4.15, bg=C_CARD_DARK)
    add_picture_fit(s7, base_dir / "figuras/refletividade.png", 0.78, 1.56, 11.77, 3.98)
    add_card(s7, 0.65, 5.75, 12.03, 1.22)
    add_bullets(s7, 0.88, 5.88, 11.6, 1.00, [
        ("Comparação com a observação:", cfg["erro_fase_pos"]),
        ("Correntes ascendentes:", f"W máx de {fmt_br(wrf['w_max_stag_ms'],2)} m/s em ({fmt_br(wrf['w_max_pico_lat'],3)}°, {fmt_br(wrf['w_max_pico_lon'],3)}°) sustenta SLW e granizo em altitude."),
    ], font_size=11.3, space_after=5)
    add_footer(s7, cfg)

    # S8
    s8 = prs.slides.add_slide(blank); set_bg(s8)
    add_header(s8, cfg["nome"], "Precipitação Acumulada Total e HAILCAST em Superfície",
               "Acumulado de 24 h (RAINC + RAINNC) e diâmetro máximo de granizo no solo no domínio d03", "15–17 min", 8)
    add_card(s8, 0.65, 1.48, 12.03, 4.15, bg=C_CARD_DARK)
    add_picture_fit(s8, base_dir / "figuras/chuva_granizo_d03.png", 0.78, 1.56, 11.77, 3.98)
    add_card(s8, 0.65, 5.75, 12.03, 1.22)
    add_bullets(s8, 0.88, 5.88, 11.6, 1.00, [
        ("Chuva acumulada (24 h):", f"Máximo no d03 de {fmt_br(wrf['chuva_acumulada_max_mm'],2)} mm e {fmt_br(wrf['chuva_acumulada_city_mm'],2)} mm em {cfg['nome']}."),
        ("HAILCAST_DIAM_MAX no solo:", f"Faixas severas de até {fmt_br(wrf['hail_max_d03_mm'],2)} mm em ({fmt_br(wrf['hail_max_lat'],2)}°, {fmt_br(wrf['hail_max_lon'],2)}°); {fmt_br(wrf['hail_max_city_mm'],2)} mm na sede."),
    ], font_size=11.3, space_after=5)
    add_footer(s8, cfg)

    # S9
    s9 = prs.slides.add_slide(blank); set_bg(s9)
    add_header(s9, cfg["nome"], "Deficiências do Modelo e Mecanismos Físicos",
               "Discussão da fase, posição, microfísica (SLW/graupel/granizo) e carregamento por hidrometeoros", "17–19 min", 9)
    cards9 = [
        ("1. Erro de Posição e Fase", cfg["erro_fase_pos"] + " Condições iniciais ERA5 (3 h) e disparo orográfico explicam o desvio.", C_CYAN),
        ("2. Acreção e SLW na Ascendente", f"Ascendentes de {fmt_br(wrf['w_max_stag_ms'],1)} m/s sustentaram {fmt_br(tab_by_var['SLW']['max_g_kg'],2)} g/kg de SLW a {fmt_br(tab_by_var['SLW']['altura_km'],2)} km, alimentando graupel ({fmt_br(tab_by_var['QGRAUP']['max_g_kg'],2)} g/kg) e granizo ({fmt_br(tab_by_var['QHAIL']['max_g_kg'],2)} g/kg).", C_EMERALD),
        ("3. Fusão vs Granizo no Solo", f"Com isoterma de 0 °C em {fmt_br(wrf['isoterma_0C_pico_nucleo_km'],2)} km, parte do granizo sofreu fusão parcial abaixo do nível de congelamento, mas as células mais intensas atingiram {fmt_br(wrf['hail_max_d03_mm'],2)} mm no HAILCAST.", C_AMBER),
        ("4. 2 Momentos e Emanuel (1994)", f"A dependência em D⁶ amplifica REFL_10CM ({fmt_br(wrf['refl_max_pico_dbz'],1)} dBZ), enquanto a massa retida de chuva e gelo reduz a flutuabilidade efetiva (modo reversível de Emanuel).", C_ROSE),
    ]
    for idx, (tit, txt, col) in enumerate(cards9):
        cx, cy = 0.65 + (idx % 2) * 6.10, 1.50 + (idx // 2) * 2.75
        add_card(s9, cx, cy, 5.93, 2.55)
        tb = s9.shapes.add_textbox(Inches(cx + 0.22), Inches(cy + 0.18), Inches(5.50), Inches(2.20))
        tf = tb.text_frame; tf.word_wrap = True
        p1 = tf.paragraphs[0]; p1.text = tit; p1.font.size = Pt(14); p1.font.bold = True; p1.font.color.rgb = col; p1.space_after = Pt(8)
        p2 = tf.add_paragraph(); p2.text = txt; p2.font.size = Pt(11.6); p2.font.color.rgb = C_WHITE
    add_footer(s9, cfg)

    # S10
    s10 = prs.slides.add_slide(blank); set_bg(s10)
    add_header(s10, cfg["nome"], "Conclusões e Reprodutibilidade no GitHub",
               "Síntese dos achados em 2 km e acervo versionado para GitHub Pages", "19–20 min", 10)
    add_card(s10, 0.65, 1.50, 6.20, 5.40)
    add_bullets(s10, 0.88, 1.72, 5.75, 4.95, [
        ("Rodada validada:", f"WRF-ARW V4.6.0 (18/6/2 km, 45 níveis) concluiu 24 h sem erros ({wrf['horarios_d03_total']} passos no d03)."),
        ("Estrutura 3D:", "Separação vertical explícita de chuva, SLW, granizo, graupel e bigorna de gelo/neve em z = (PH+PHB)/9,81."),
        ("Impacto em superfície:", f"Chuva máx de {fmt_br(wrf['chuva_acumulada_max_mm'],2)} mm e HAILCAST máx de {fmt_br(wrf['hail_max_d03_mm'],2)} mm."),
        ("Material versionado:", f"wps/namelist.wps, rodadas/r1_{cfg['slug']}/namelist.input, RELATORIO_RODADA.md, index.html, PDF e 3d/*.html."),
    ], font_size=12.0, space_after=10)
    add_card(s10, 7.05, 1.50, 5.63, 5.40, bg=C_CARD_DARK)
    add_picture_fit(s10, base_dir / "figuras/3d_QHAIL.png", 7.15, 1.60, 5.43, 5.20)
    add_footer(s10, cfg)

    out_pptx = base_dir / "apresentacao" / f"apresentacao_wrf_{cfg['slug']}.pptx"
    prs.save(str(out_pptx))
    return out_pptx


def build_case(cfg):
    base_dir = BASE_ROOT / cfg["dir_name"]
    slug = cfg["slug"]
    with open(base_dir / "dados" / f"metricas_wrf_{slug}.json", encoding="utf-8") as f:
        wrf = json.load(f)
    with open(base_dir / "dados" / "tabela_maximos.csv", encoding="utf-8") as f:
        tab = list(csv.DictReader(f))

    (base_dir / ".gitignore").write_text(GITIGNORE, encoding="utf-8")
    (base_dir / "sessoes" / "README.md").write_text(
        f"# Visualização 3D e Cenas dos Hidrometeoros (`sessoes/`)\n\n"
        f"Renderização 3D dos 7 hidrometeoros (`QCLOUD`, `QRAIN`, `QICE`, `QSNOW`, `QGRAUP`, `QHAIL` e `SLW`) para o pico **`{wrf['it_pico']} UTC`** no `d03` (`2 km`) de **{cfg['nome']} ({cfg['data_lbl']})**:\n\n"
        f"- **Altura geopotencial real:** `z = (PH + PHB) / 9,81`, exagero vertical `3×`, câmera fixa (`elev=22°, azim=-55°`), cores e limiares padronizados.\n"
        f"- **PNGs estáticos:** `figuras/3d_*.png` via `marching_cubes`.\n"
        f"- **Explorador interativo:** `3d/*.html` (`plotly.graph_objects.Isosurface`).\n",
        encoding="utf-8",
    )

    # RELATORIO_RODADA.md
    rows_md = "\n".join(
        f"| {r['nome']} | `{fmt_br(r['max_g_kg'],3)}` | `{fmt_br(r['altura_km'],2)}` | `{fmt_br(r['temperatura_C'],1)}` | `{fmt_br(r['pressao_hPa'],1)}` | `{fmt_br(r['limiar_g_kg'],2)}` |"
        for r in tab
    )
    (base_dir / "RELATORIO_RODADA.md").write_text(
        f"# Rodada `r1_{slug}`\n\n"
        f"- **Caso:** {cfg['nome']} (`{cfg['data_lbl']}`) — {cfg['obs_resumo']}.\n"
        f"- **Ambiente:** Cluster **VLab (UFSC)**; `WRF-ARW V4.6.0`; **`16` núcleos MPI**.\n"
        f"- **Dados de entrada:** **ERA5** (`NSF NCAR ERA5 Open Data` via `era5_to_int`), a cada `3` h, janela `{wrf['inicio_utc']}` a `{wrf['fim_utc']}` UTC (`24 h`).\n"
        f"- **Domínios:** `18 / 6 / 2 km` (`58×58`, `79×79`, `97×97`), `45` níveis até `50 hPa`, centrado em `({wrf['city_lat']}, {wrf['city_lon']})`.\n"
        f"- **Física:** `mp_physics = 9` (Milbrandt-Yau 2 momentos), `cu_physics = 3, 0, 0` (Grell-Freitas só no `d01`), `bl_pbl_physics = 1` (YSU), `sf_sfclay_physics = 1` (MM5), `sf_surface_physics = 2` (Noah LSM), `ra_lw/sw = 4/4` (RRTMG), `do_radar_ref = 1`, `hailcast_opt = 0, 0, 1`, passo adaptativo (`target_cfl = 1.2`).\n"
        f"- **Terminou com SUCCESS?** **Sim** (`SUCCESS COMPLETE WRF`, `{wrf['horarios_d03_total']}` saídas no `d03`).\n"
        f"- **Alvo (`{wrf['it_alvo']} UTC`) e Pico (`{wrf['it_pico']} UTC`):** alvo = `{fmt_br(wrf['refl_max_alvo_dbz'],2)} dBZ` (`{fmt_br(wrf['refl_max_alvo_dist_city_km'],1)} km`); pico = `{fmt_br(wrf['refl_max_pico_dbz'],2)} dBZ` (`{fmt_br(wrf['refl_max_pico_dist_city_km'],1)} km`), `W` máx = `{fmt_br(wrf['w_max_stag_ms'],2)} m/s`, chuva máx = `{fmt_br(wrf['chuva_acumulada_max_mm'],2)} mm` (cidade: `{fmt_br(wrf['chuva_acumulada_city_mm'],2)} mm`), HAILCAST máx = `{fmt_br(wrf['hail_max_d03_mm'],2)} mm` (cidade: `{fmt_br(wrf['hail_max_city_mm'],2)} mm`).\n\n"
        f"| Hidrometeoro | Máx (`g/kg`) | `z` (`km`) | `T` (`°C`) | `P` (`hPa`) | Limiar 3D |\n"
        f"| :--- | :---: | :---: | :---: | :---: | :---: |\n{rows_md}\n\n"
        f"- **Resultado em uma frase:** {cfg['erro_fase_pos']}\n",
        encoding="utf-8",
    )

    pdf_rel = f"apresentacao/apresentacao_wrf_{slug}.pdf"
    pptx_rel = f"apresentacao/apresentacao_wrf_{slug}.pptx"

    # README.md
    (base_dir / "README.md").write_text(
        f"# Seminário Final (Parte 2): WRF-ARW 3D — {cfg['nome']} ({cfg['data_lbl']})\n\n"
        f"**Disciplina:** FSC7116 — Meteorologia de Mesoescala (UFSC) | **Docente:** Prof. Dr. Reinaldo Haas\n\n"
        f"## Links Principais\n\n"
        f"- **Página Web (GitHub Pages):** [index.html](index.html)\n"
        f"- **Apresentação PDF (10 slides):** [{pdf_rel}]({pdf_rel})\n"
        f"- **Apresentação PowerPoint:** [{pptx_rel}]({pptx_rel})\n"
        f"- **Apresentação Interativa Web:** [apresentacao_parte2.html](apresentacao_parte2.html)\n"
        f"- **Relatório da Rodada:** [RELATORIO_RODADA.md](RELATORIO_RODADA.md)\n\n"
        f"## Síntese Auditada (`d03`, 2 km)\n\n"
        f"- **Evento:** {cfg['obs_resumo']}.\n"
        f"- **Pico simulado (`{wrf['it_pico']} UTC`):** `REFL_10CM = {fmt_br(wrf['refl_max_pico_dbz'],2)} dBZ`, `W = {fmt_br(wrf['w_max_stag_ms'],2)} m/s`, chuva máx = `{fmt_br(wrf['chuva_acumulada_max_mm'],2)} mm`, HAILCAST máx = `{fmt_br(wrf['hail_max_d03_mm'],2)} mm`.\n\n"
        f"| Hidrometeoro | Máx (`g/kg`) | `z` (`km`) | `T` (`°C`) | `P` (`hPa`) | Limiar 3D |\n"
        f"| :--- | :---: | :---: | :---: | :---: | :---: |\n{rows_md}\n",
        encoding="utf-8",
    )

    # index.html
    rows_html = "".join(
        f"<tr><td><code>{r['variavel']}</code> — {r['nome'].split(' (')[0]}</td><td style='text-align:right'><b>{fmt_br(r['max_g_kg'],3)}</b></td>"
        f"<td style='text-align:right'>{fmt_br(r['altura_km'],2)}</td><td style='text-align:right'>{fmt_br(r['temperatura_C'],1)}</td>"
        f"<td style='text-align:right'>{fmt_br(r['pressao_hPa'],1)}</td><td style='text-align:right'>{fmt_br(r['limiar_g_kg'],2)}</td></tr>"
        for r in tab
    )
    tab_d = {r["variavel"]: r for r in tab}
    (base_dir / "index.html").write_text(f"""<!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>WRF-ARW {cfg['data_lbl']} — {cfg['nome']} (FSC7116)</title>
<style>
:root {{ --bg:#0b132b; --card:#131e3a; --border:#2e4066; --txt:#f8fafc; --muted:#94a3b8; --cyan:#38bdf8; --amber:#fbbf24; }}
* {{ box-sizing:border-box; }} body {{ margin:0; font:16px/1.6 system-ui,sans-serif; background:var(--bg); color:var(--txt); padding:24px; }}
main {{ max-width:1180px; margin:0 auto; display:grid; gap:22px; }}
.hero, section {{ background:var(--card); border:1px solid var(--border); border-radius:12px; padding:22px 26px; }}
h1 {{ margin:0 0 8px; font-size:28px; }} h2 {{ margin:0 0 14px; font-size:20px; color:var(--cyan); border-bottom:1px solid var(--border); padding-bottom:6px; }}
.badge {{ display:inline-block; background:#1e293b; border:1px solid var(--amber); color:var(--amber); padding:3px 10px; border-radius:999px; font-size:13px; font-weight:700; margin-bottom:10px; }}
.kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(200px,1fr)); gap:12px; margin-top:14px; }}
.kpi {{ background:#0f172a; border:1px solid var(--border); border-radius:8px; padding:12px 14px; }} .kpi b {{ display:block; font-size:22px; color:var(--cyan); }}
.grid2 {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(340px,1fr)); gap:16px; }} .grid4 {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(230px,1fr)); gap:12px; }}
figure {{ margin:0; background:#0f172a; border:1px solid var(--border); border-radius:8px; padding:10px; }} figure img {{ width:100%; border-radius:6px; display:block; }}
figcaption {{ margin-top:6px; font-size:13.5px; color:var(--muted); }}
table {{ width:100%; border-collapse:collapse; background:#0f172a; border-radius:8px; overflow:hidden; margin-top:8px; }}
th, td {{ border:1px solid var(--border); padding:8px 10px; font-size:14px; }} th {{ background:#1e293b; color:var(--cyan); text-align:left; }}
.abas {{ display:flex; flex-wrap:wrap; gap:8px; margin-bottom:12px; }}
.btn3d {{ background:#0f172a; color:var(--txt); border:1px solid var(--border); border-radius:6px; padding:6px 12px; cursor:pointer; font:inherit; font-size:14px; }}
.btn3d.ativo {{ background:#0284c7; border-color:var(--cyan); font-weight:700; }}
iframe {{ width:100%; height:620px; border:1px solid var(--border); border-radius:8px; background:#fff; }}
a {{ color:var(--cyan); text-decoration:none; font-weight:600; }} code {{ background:#0f172a; padding:2px 5px; border-radius:4px; color:var(--amber); font-size:13.5px; }}
.links {{ display:flex; flex-wrap:wrap; gap:10px; margin-top:14px; }} .links a {{ background:#0f172a; border:1px solid var(--border); padding:8px 13px; border-radius:8px; font-size:14px; }}
</style></head><body><main>
<div class="hero">
  <span class="badge">UFSC • FSC7116 Meteorologia de Mesoescala • Seminário Final (Parte 2: WRF-ARW 3D)</span>
  <h1>Simulação WRF-ARW — {cfg['nome']} ({cfg['data_lbl']})</h1>
  <p><b>Observação:</b> {cfg['obs_resumo']}. Rodada explícita (<code>18 / 6 / 2 km</code>) com <b>Milbrandt-Yau 2 momentos</b> (<code>mp_physics = 9</code>) e ERA5 (<code>3 h</code>).</p>
  <div class="kpis">
    <div class="kpi"><span>Pico REFL_10CM ({wrf['it_pico'][11:16]}Z)</span><b>{fmt_br(wrf['refl_max_pico_dbz'],1)} dBZ</b><small>Alvo: {fmt_br(wrf['refl_max_alvo_dbz'],1)} dBZ ({fmt_br(wrf['refl_max_alvo_dist_city_km'],1)} km)</small></div>
    <div class="kpi"><span>Ascendente Máxima (W)</span><b>{fmt_br(wrf['w_max_stag_ms'],1)} m/s</b><small>a {fmt_br(wrf['w_max_pico_dist_city_km'],1)} km da cidade</small></div>
    <div class="kpi"><span>QGRAUP / QHAIL / SLW</span><b>{fmt_br(tab_d['QGRAUP']['max_g_kg'],2)} / {fmt_br(tab_d['QHAIL']['max_g_kg'],2)} / {fmt_br(tab_d['SLW']['max_g_kg'],2)}</b><small>máximos em g/kg no d03</small></div>
    <div class="kpi"><span>Chuva / HAILCAST Solo</span><b>{fmt_br(wrf['chuva_acumulada_max_mm'],1)} / {fmt_br(wrf['hail_max_d03_mm'],1)} mm</b><small>Cidade: {fmt_br(wrf['chuva_acumulada_city_mm'],1)} / {fmt_br(wrf['hail_max_city_mm'],1)} mm</small></div>
  </div>
  <div class="links">
    <a href="{pdf_rel}">Apresentação PDF (10 Slides)</a>
    <a href="{pptx_rel}">Slides (.pptx)</a>
    <a href="apresentacao_parte2.html">Apresentação Web</a>
    <a href="RELATORIO_RODADA.md">RELATORIO_RODADA.md</a>
    <a href="wps/namelist.wps">namelist.wps</a>
    <a href="rodadas/r1_{slug}/namelist.input">namelist.input</a>
  </div>
</div>
<section><h2>1. Domínios Aninhados e Evolução Temporal (d03, 2 km)</h2>
  <div class="grid2">
    <figure><img src="figuras/dominios.png" alt="Domínios WRF"><figcaption>Aninhamento Lambert 18 / 6 / 2 km (58×58 / 79×79 / 97×97) centrado em {cfg['nome']}.</figcaption></figure>
    <figure><img src="figuras/serie_temporal.png" alt="Série temporal d03"><figcaption>Evolução de REFL_10CM, W, QGRAUP e QHAIL no d03 ({wrf['inicio_utc']} → {wrf['fim_utc']} UTC).</figcaption></figure>
  </div>
  <table><thead><tr><th>Componente</th><th>Opção</th><th>Justificativa</th></tr></thead><tbody>
    <tr><td>Microfísica</td><td><code>mp_physics = 9</code> (Milbrandt-Yau)</td><td>2 momentos com separação explícita de graupel (<code>QGRAUP</code>) e granizo (<code>QHAIL</code>).</td></tr>
    <tr><td>Cumulus</td><td><code>cu_physics = 3, 0, 0</code></td><td>Grell-Freitas apenas no d01 (18 km); desligado em d02/d03 para convecção explícita.</td></tr>
    <tr><td>CLP / Superfície / Radiação</td><td>YSU (1) / MM5 (1) / Noah (2) / RRTMG (4)</td><td>Fluxos turbulentos, cobertura de nuvens (<code>icloud = 1</code>), <code>do_radar_ref = 1</code> e <code>hailcast_opt = 0,0,1</code>.</td></tr>
  </tbody></table>
</section>
<section><h2>2. Visualização 3D por Hidrometeoro (z = (PH + PHB)/9,81)</h2>
  <div class="grid4">
    <figure><img src="figuras/3d_QCLOUD.png" alt="3D QCLOUD"><figcaption>QCLOUD ≥ 0,10 g/kg (máx {fmt_br(tab_d['QCLOUD']['max_g_kg'],2)})</figcaption></figure>
    <figure><img src="figuras/3d_QRAIN.png" alt="3D QRAIN"><figcaption>QRAIN ≥ 0,50 g/kg (máx {fmt_br(tab_d['QRAIN']['max_g_kg'],2)})</figcaption></figure>
    <figure><img src="figuras/3d_QICE.png" alt="3D QICE"><figcaption>QICE ≥ 0,05 g/kg (máx {fmt_br(tab_d['QICE']['max_g_kg'],2)})</figcaption></figure>
    <figure><img src="figuras/3d_QSNOW.png" alt="3D QSNOW"><figcaption>QSNOW ≥ 0,10 g/kg (máx {fmt_br(tab_d['QSNOW']['max_g_kg'],2)})</figcaption></figure>
    <figure><img src="figuras/3d_QGRAUP.png" alt="3D QGRAUP"><figcaption>QGRAUP ≥ 0,50 g/kg (máx {fmt_br(tab_d['QGRAUP']['max_g_kg'],2)})</figcaption></figure>
    <figure><img src="figuras/3d_QHAIL.png" alt="3D QHAIL"><figcaption>QHAIL ≥ 0,10 g/kg (máx {fmt_br(tab_d['QHAIL']['max_g_kg'],2)})</figcaption></figure>
    <figure><img src="figuras/3d_SLW.png" alt="3D SLW"><figcaption>SLW ≥ 0,20 g/kg (máx {fmt_br(tab_d['SLW']['max_g_kg'],2)})</figcaption></figure>
    <figure><img src="figuras/3d_todos.png" alt="3D Todos"><figcaption>Todos combinados + SLW (exagero 3×)</figcaption></figure>
  </div>
  <div class="abas" style="margin-top:14px">
    <button type="button" onclick="troca3d('todos', this)" class="btn3d ativo">Todos + SLW</button>
    <button type="button" onclick="troca3d('QCLOUD', this)" class="btn3d">QCLOUD</button>
    <button type="button" onclick="troca3d('QRAIN', this)" class="btn3d">QRAIN</button>
    <button type="button" onclick="troca3d('QICE', this)" class="btn3d">QICE</button>
    <button type="button" onclick="troca3d('QSNOW', this)" class="btn3d">QSNOW</button>
    <button type="button" onclick="troca3d('QGRAUP', this)" class="btn3d">QGRAUP</button>
    <button type="button" onclick="troca3d('QHAIL', this)" class="btn3d">QHAIL</button>
    <button type="button" onclick="troca3d('SLW', this)" class="btn3d">SLW</button>
  </div>
  <iframe id="frame3d" src="3d/todos.html" title="Hidrometeoros 3D Interativos"></iframe>
</section>
<section><h2>3. Corte Vertical e Tabela Auditada ({wrf['it_pico']} UTC)</h2>
  <div class="grid2">
    <figure><img src="figuras/corte_vertical.png" alt="Corte vertical"><figcaption>Corte O–L em W máx ({fmt_br(wrf['w_max_pico_ms'],1)} m/s) com isotermas 0, −20 e −40 °C.</figcaption></figure>
    <div><table><thead><tr><th>Hidrometeoro</th><th style="text-align:right">Máx (g/kg)</th><th style="text-align:right">z (km)</th><th style="text-align:right">T (°C)</th><th style="text-align:right">P (hPa)</th><th style="text-align:right">Limiar</th></tr></thead><tbody>{rows_html}</tbody></table></div>
  </div>
</section>
<section><h2>4. Refletividade, Chuva/HAILCAST e Análise Física</h2>
  <div class="grid2">
    <figure><img src="figuras/refletividade.png" alt="Refletividade composta"><figcaption>REFL_10CM no alvo ({wrf['it_alvo']} UTC: {fmt_br(wrf['refl_max_alvo_dbz'],1)} dBZ) e no pico ({wrf['it_pico']} UTC: {fmt_br(wrf['refl_max_pico_dbz'],1)} dBZ).</figcaption></figure>
    <figure><img src="figuras/chuva_granizo_d03.png" alt="Chuva e HAILCAST"><figcaption>Chuva acumulada (máx {fmt_br(wrf['chuva_acumulada_max_mm'],1)} mm) e HAILCAST_DIAM_MAX (máx {fmt_br(wrf['hail_max_d03_mm'],2)} mm).</figcaption></figure>
  </div>
  <ul>
    <li><b>Comparação com a observação:</b> {cfg['erro_fase_pos']}</li>
    <li><b>Microfísica e Emanuel (1994):</b> <code>SLW</code> ({fmt_br(tab_d['SLW']['max_g_kg'],2)} g/kg) sustentou <code>QGRAUP</code> ({fmt_br(tab_d['QGRAUP']['max_g_kg'],2)} g/kg) e <code>QHAIL</code> ({fmt_br(tab_d['QHAIL']['max_g_kg'],2)} g/kg); o carregamento de água condensada modula a flutuabilidade como no processo reversível de Emanuel.</li>
  </ul>
</section>
</main>
<script>function troca3d(nome,btn){{document.getElementById('frame3d').src='3d/'+nome+'.html';document.querySelectorAll('.btn3d').forEach(b=>b.classList.remove('ativo'));btn.classList.add('ativo');}}</script>
</body></html>""", encoding="utf-8")

    # apresentacao_parte2.html
    (base_dir / "apresentacao_parte2.html").write_text(f"""<!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Parte 2: WRF {cfg['nome']} ({cfg['data_lbl']})</title>
<style>
:root {{ --bg:#0b132b; --card:#131e3a; --border:#2e4066; --txt:#f8fafc; --muted:#94a3b8; --cyan:#38bdf8; --amber:#fbbf24; }}
* {{ box-sizing:border-box; }} body {{ margin:0; background:var(--bg); color:var(--txt); font:17px/1.5 system-ui,sans-serif; }}
.barra {{ position:sticky; top:0; display:flex; align-items:center; gap:10px; padding:10px 18px; background:var(--card); border-bottom:1px solid var(--border); }}
.barra .titulo {{ font-weight:700; margin-right:auto; color:var(--cyan); }}
.barra button, .barra a {{ font:inherit; font-size:14px; color:var(--txt); background:#1e293b; border:1px solid var(--border); border-radius:6px; padding:5px 11px; cursor:pointer; text-decoration:none; }}
main {{ max-width:1240px; margin:16px auto; padding:0 16px; }}
.slide {{ background:var(--card); border:1px solid var(--border); border-radius:12px; padding:22px 26px; min-height:78vh; display:flex; flex-direction:column; gap:14px; }}
.slide[hidden] {{ display:none; }} header {{ display:flex; justify-content:space-between; border-bottom:2px solid var(--cyan); padding-bottom:10px; }}
.num {{ margin:0; color:var(--amber); font-weight:700; font-size:14px; }} h2 {{ margin:2px 0 0; font-size:26px; }} .tempo {{ color:var(--amber); font-weight:700; }}
.duas {{ display:grid; grid-template-columns:1fr 1.15fr; gap:20px; align-items:center; }}
figure {{ margin:0; background:#0f172a; border:1px solid var(--border); border-radius:8px; padding:10px; }} figure img {{ width:100%; border-radius:6px; display:block; }}
figcaption {{ font-size:13.5px; color:var(--muted); margin-top:6px; }} a {{ color:var(--cyan); }} code {{ background:#0f172a; padding:2px 5px; border-radius:4px; color:var(--amber); }}
</style></head><body>
<nav class="barra"><span class="titulo">FSC7116 — {cfg['nome']} ({cfg['data_lbl']})</span>
<button id="ant">◀ Anterior</button><span id="ind">1 / 10</span><button id="prox">Próximo ▶</button>
<a href="{pdf_rel}">Slides PDF</a><a href="index.html">Página GitHub Pages</a></nav>
<main>
<section class="slide" id="s1"><header><div><p class="num">Slide 1/10</p><h2>1/10 — Caso {cfg['nome']} ({cfg['data_lbl']})</h2></div><p class="tempo">00–02 min</p></header><div class="duas"><div><ul><li><b>Observado:</b> {cfg['obs_resumo']}</li><li><b>Simulado:</b> WRF V4.6.0 (18/6/2 km), pico {fmt_br(wrf['refl_max_pico_dbz'],1)} dBZ e W={fmt_br(wrf['w_max_stag_ms'],1)} m/s.</li></ul></div><figure><img src="figuras/dominios.png"><figcaption>Domínios 18/6/2 km.</figcaption></figure></div></section>
<section class="slide" hidden id="s2"><header><div><p class="num">Slide 2/10</p><h2>2/10 — Contexto e Alvo ({cfg['alvo_lbl']})</h2></div><p class="tempo">02–04 min</p></header><div class="duas"><div><ul><li><b>Alvo:</b> {wrf['it_alvo']} UTC ({fmt_br(wrf['refl_max_alvo_dbz'],1)} dBZ a {fmt_br(wrf['refl_max_alvo_dist_city_km'],1)} km).</li><li><b>Isoterma 0 °C:</b> {fmt_br(wrf['isoterma_0C_city_pico_km'],2)} km sobre a cidade.</li></ul></div><figure><img src="figuras/dominios.png"><figcaption>Relevo HGT_M.</figcaption></figure></div></section>
<section class="slide" hidden id="s3"><header><div><p class="num">Slide 3/10</p><h2>3/10 — Grade WPS (18 / 6 / 2 km)</h2></div><p class="tempo">04–06 min</p></header><div class="duas"><div><ul><li>58×58 / 79×79 / 97×97 pontos, 45 níveis até 50 hPa, ERA5 a cada 3 h.</li></ul></div><figure><img src="figuras/dominios.png"><figcaption>Folga de 96 km no d03.</figcaption></figure></div></section>
<section class="slide" hidden id="s4"><header><div><p class="num">Slide 4/10</p><h2>4/10 — Física (namelist.input)</h2></div><p class="tempo">06–08 min</p></header><div class="duas"><div><ul><li>Milbrandt-Yau (mp=9), cu=3,0,0, YSU, Noah, RRTMG, HAILCAST, passo adaptativo.</li></ul></div><figure><img src="figuras/serie_temporal.png"><figcaption>Série temporal no d03.</figcaption></figure></div></section>
<section class="slide" hidden id="s5"><header><div><p class="num">Slide 5/10</p><h2>5/10 — Hidrometeoros 3D</h2></div><p class="tempo">08–11 min</p></header><div class="duas"><div><ul><li>Altura real z=(PH+PHB)/9,81, exagero 3×, limiares fixos e cenas interativas em 3d/*.html.</li></ul></div><figure><img src="figuras/3d_todos.png"><figcaption>Todos os 7 hidrometeoros.</figcaption></figure></div></section>
<section class="slide" hidden id="s6"><header><div><p class="num">Slide 6/10</p><h2>6/10 — Corte Vertical ({wrf['it_pico']} UTC)</h2></div><p class="tempo">11–13 min</p></header><div class="duas"><div><ul><li>QGRAUP={fmt_br(tab_d['QGRAUP']['max_g_kg'],2)} g/kg, SLW={fmt_br(tab_d['SLW']['max_g_kg'],2)} g/kg, QHAIL={fmt_br(tab_d['QHAIL']['max_g_kg'],2)} g/kg.</li></ul></div><figure><img src="figuras/corte_vertical.png"><figcaption>Corte O–L no núcleo de W máx.</figcaption></figure></div></section>
<section class="slide" hidden id="s7"><header><div><p class="num">Slide 7/10</p><h2>7/10 — Refletividade Composta</h2></div><p class="tempo">13–15 min</p></header><div class="duas"><div><ul><li>{cfg['erro_fase_pos']}</li></ul></div><figure><img src="figuras/refletividade.png"><figcaption>Alvo vs Pico no d03.</figcaption></figure></div></section>
<section class="slide" hidden id="s8"><header><div><p class="num">Slide 8/10</p><h2>8/10 — Chuva e HAILCAST</h2></div><p class="tempo">15–17 min</p></header><div class="duas"><div><ul><li>Chuva máx: {fmt_br(wrf['chuva_acumulada_max_mm'],1)} mm (cidade {fmt_br(wrf['chuva_acumulada_city_mm'],1)} mm).</li><li>HAILCAST máx: {fmt_br(wrf['hail_max_d03_mm'],2)} mm.</li></ul></div><figure><img src="figuras/chuva_granizo_d03.png"><figcaption>Acumulado de chuva e HAILCAST.</figcaption></figure></div></section>
<section class="slide" hidden id="s9"><header><div><p class="num">Slide 9/10</p><h2>9/10 — Deficiências e Mecanismos</h2></div><p class="tempo">17–19 min</p></header><div class="duas"><div><ul><li>Sensibilidade D⁶ na refletividade, fusão abaixo de 0 °C e carregamento por hidrometeoros (Emanuel 1994).</li></ul></div><figure><img src="figuras/3d_SLW.png"><figcaption>SLW 3D.</figcaption></figure></div></section>
<section class="slide" hidden id="s10"><header><div><p class="num">Slide 10/10</p><h2>10/10 — Conclusões e GitHub</h2></div><p class="tempo">19–20 min</p></header><div class="duas"><div><ul><li><a href="RELATORIO_RODADA.md">RELATORIO_RODADA.md</a>, <a href="index.html">index.html</a> e <a href="{pdf_rel}">PDF</a>.</li></ul></div><figure><img src="figuras/3d_QHAIL.png"><figcaption>QHAIL 3D.</figcaption></figure></div></section>
</main>
<script>const slides=[...document.querySelectorAll('.slide')];let i=0;function go(n){{slides[i].hidden=true;i=(n+slides.length)%slides.length;slides[i].hidden=false;document.getElementById('ind').textContent=(i+1)+' / '+slides.length;}}document.getElementById('ant').onclick=()=>go(i-1);document.getElementById('prox').onclick=()=>go(i+1);document.addEventListener('keydown',e=>{{if(e.key==='ArrowRight')go(i+1);if(e.key==='ArrowLeft')go(i-1);}});</script>
</body></html>""", encoding="utf-8")

    # Copy this builder as reference script inside scripts/
    (base_dir / "scripts" / f"gerar_apresentacao_wrf_{slug}.py").write_text(
        pathlib.Path(__file__).read_text(encoding="utf-8"), encoding="utf-8"
    )
    out_pptx = build_pptx(cfg, base_dir, wrf, tab)
    print(f"BUILT_OK: {cfg['dir_name']} -> {out_pptx.name}")


if __name__ == "__main__":
    for c in CASES:
        build_case(c)
