"""
PowerPoint Üretici — Proje Ağı & VNS Sunumu
Çalıştır: python3 build_pptx.py
"""

import io, math, textwrap
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import matplotlib.patheffects as pe
import numpy as np

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from pptx.enum.dml import MSO_THEME_COLOR
import pptx.oxml.ns as nsmap
from lxml import etree

# ── Renk Paleti ─────────────────────────────────────────────
C_BG       = RGBColor(0x0A, 0x0E, 0x1A)   # koyu lacivert arka plan
C_BG2      = RGBColor(0x0D, 0x13, 0x21)   # ikincil arka plan
C_BLUE     = RGBColor(0x4F, 0x8E, 0xF7)   # ana mavi
C_PURPLE   = RGBColor(0x8B, 0x5C, 0xF6)   # mor
C_GREEN    = RGBColor(0x10, 0xB9, 0x81)   # yeşil
C_ORANGE   = RGBColor(0xF5, 0x9E, 0x0B)   # turuncu
C_RED      = RGBColor(0xEF, 0x44, 0x44)   # kırmızı
C_CYAN     = RGBColor(0x06, 0xB6, 0xD4)   # cyan
C_WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
C_LGRAY    = RGBColor(0xE8, 0xEA, 0xF0)
C_GRAY     = RGBColor(0x9B, 0xA3, 0xB8)
C_DGRAY    = RGBColor(0x6B, 0x72, 0x80)
C_CARD     = RGBColor(0x14, 0x1A, 0x2E)   # kart arka planı
C_ACCENT   = RGBColor(0x1E, 0x26, 0x40)   # vurgu alanı

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)

# ── Matplotlib Stili ─────────────────────────────────────────
MPL_STYLE = {
    'figure.facecolor': '#0D1321',
    'axes.facecolor':   '#141A2E',
    'axes.edgecolor':   '#2D3748',
    'text.color':       '#E8EAF0',
    'axes.labelcolor':  '#9BA3B8',
    'xtick.color':      '#6B7280',
    'ytick.color':      '#6B7280',
    'grid.color':       '#1E2640',
    'grid.alpha':       1.0,
    'font.family':      'sans-serif',
    'axes.spines.top':    False,
    'axes.spines.right':  False,
}
plt.rcParams.update(MPL_STYLE)


# ═══════════════════════════════════════════════════════════
# YARDIMCI FONKSİYONLAR
# ═══════════════════════════════════════════════════════════

def fig_to_image(fig) -> io.BytesIO:
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=180, bbox_inches='tight',
                facecolor=fig.get_facecolor())
    plt.close(fig)
    buf.seek(0)
    return buf


def rgb(r,g,b): return RGBColor(r,g,b)


def set_bg(slide, color: RGBColor = C_BG):
    """Slayt arka planını düz renkle doldur"""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill_color=None, line_color=None, line_width=Pt(0)):
    shape = slide.shapes.add_shape(
        pptx.enum.shapes.MSO_SHAPE_TYPE.AUTO_SHAPE if False else 1,  # MSO_SHAPE.RECTANGLE
        x, y, w, h
    )
    shape.line.width = line_width
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
    else:
        shape.line.fill.background()
    return shape


def add_textbox(slide, text, x, y, w, h,
                font_size=Pt(14), bold=False, color=C_LGRAY,
                align=PP_ALIGN.LEFT, font_name='Calibri', wrap=True,
                italic=False):
    txBox = slide.shapes.add_textbox(x, y, w, h)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = font_size
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = font_name
    return txBox


def add_slide_header(prs, title, subtitle, slide_num_label):
    """Slayta standart başlık ekle"""
    slide_layout = prs.slide_layouts[6]  # blank
    slide = prs.slides.add_slide(slide_layout)
    set_bg(slide)
    
    # Sol üst numara bloğu
    num_box = add_rect(slide,
        Inches(0.3), Inches(0.2),
        Inches(0.7), Inches(0.55),
        fill_color=C_ACCENT, line_color=C_BLUE, line_width=Pt(1)
    )
    add_textbox(slide, slide_num_label,
        Inches(0.3), Inches(0.2), Inches(0.7), Inches(0.55),
        font_size=Pt(16), bold=True, color=C_BLUE, align=PP_ALIGN.CENTER
    )
    
    # Başlık çizgisi
    line = add_rect(slide,
        Inches(1.15), Inches(0.35), Inches(11.8), Inches(0.04),
        fill_color=C_BLUE
    )
    
    # Başlık
    add_textbox(slide, title,
        Inches(1.15), Inches(0.18), Inches(11.8), Inches(0.6),
        font_size=Pt(24), bold=True, color=C_WHITE
    )
    
    # Alt başlık
    add_textbox(slide, subtitle,
        Inches(1.15), Inches(0.7), Inches(11.8), Inches(0.4),
        font_size=Pt(12), color=C_GRAY
    )
    
    # Alt çizgi dekorasyon
    add_rect(slide,
        Inches(0), Inches(7.35), SLIDE_W, Inches(0.15),
        fill_color=C_ACCENT
    )
    add_rect(slide,
        Inches(0), Inches(7.35), Inches(4), Inches(0.08),
        fill_color=C_BLUE
    )
    
    return slide


def add_card(slide, x, y, w, h, title=None, title_color=C_BLUE,
             fill=C_CARD, border=C_BLUE):
    """Kart bileşeni"""
    card = add_rect(slide, x, y, w, h, fill_color=fill, line_color=border, line_width=Pt(1))
    if title:
        add_textbox(slide, title,
            x + Inches(0.15), y + Inches(0.1),
            w - Inches(0.3), Inches(0.35),
            font_size=Pt(13), bold=True, color=title_color
        )
    return card


def add_bullet_list(slide, items, x, y, w, h,
                    font_size=Pt(12), color=C_GRAY, bullet='●',
                    line_spacing=Inches(0.38)):
    for i, item in enumerate(items):
        add_textbox(slide, f"{bullet}  {item}",
            x, y + i * line_spacing, w, Inches(0.4),
            font_size=font_size, color=color
        )


# ═══════════════════════════════════════════════════════════
# CANVAS / MATPLOTLIB GÖRSELLER
# ═══════════════════════════════════════════════════════════

def make_project_network_fig(highlight_critical=True, crash=None,
                              title="Proje Ağı — Ev İnşaatı Örneği"):
    """NetworkX benzeri ağ grafiği (matplotlib ile)"""
    fig, ax = plt.subplots(figsize=(11, 4.5))
    ax.set_xlim(-0.5, 8.5)
    ax.set_ylim(-0.8, 2.3)
    ax.set_title(title, fontsize=13, fontweight='bold',
                 color='#E8EAF0', pad=10)
    ax.set_axis_off()
    
    nodes = {
        1: (0.3, 1.0),
        2: (2.5, 1.0),
        3: (4.5, 1.8),
        4: (4.5, 0.2),
        5: (6.5, 1.0),
        6: (8.2, 1.0),
    }
    
    arcs = [
        (1, 2, 'A', 4,  True),
        (2, 3, 'B', 10, True),
        (2, 4, 'C', 6,  False),
        (3, 5, 'D', 4,  True),
        (4, 5, 'E', 2,  False),
        (5, 6, 'F', 3,  True),
    ]
    
    for (src, dst, lbl, dur, crit) in arcs:
        x1, y1 = nodes[src]
        x2, y2 = nodes[dst]
        color = '#EF4444' if crit and highlight_critical else '#4F8EF7'
        lw    = 2.5 if crit and highlight_critical else 1.5
        ax.annotate('', xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle='->', color=color,
                                   lw=lw, mutation_scale=18,
                                   shrinkA=18, shrinkB=18))
        mx, my = (x1+x2)/2, (y1+y2)/2 + 0.18
        ax.text(mx, my, f"{lbl}({dur}d)", ha='center', va='bottom',
                fontsize=9, color='#FFD700' if crit and highlight_critical else '#93C5FD',
                fontweight='bold',
                bbox=dict(boxstyle='round,pad=0.2', fc='#0D1321', alpha=0.85, ec='none'))
    
    et = {1:0, 2:4, 3:14, 4:10, 5:18, 6:21}
    lt = {1:0, 2:4, 3:14, 4:14, 5:18, 6:21}
    
    for nid, (x, y) in nodes.items():
        crit = et[nid] == lt[nid]
        facecolor = '#EF4444' if crit else '#4F8EF7'
        ec_color  = '#FCA5A5' if crit else '#BFDBFE'
        circle = plt.Circle((x, y), 0.22, color=facecolor, zorder=5, ec=ec_color, lw=1.5)
        ax.add_patch(circle)
        ax.text(x, y, str(nid), ha='center', va='center', fontsize=13,
                fontweight='bold', color='white', zorder=6)
        ax.text(x, y-0.38, f"ET={et[nid]}", ha='center', va='top',
                fontsize=7.5, color='#9BA3B8')
    
    # Legend
    leg_items = [
        mpatches.Patch(color='#EF4444', label='Kritik Yol (TF=0)'),
        mpatches.Patch(color='#4F8EF7', label='Kritik Olmayan Aktivite'),
    ]
    ax.legend(handles=leg_items, loc='lower right', fontsize=9,
              facecolor='#141A2E', labelcolor='#C9D1D9', framealpha=0.9,
              edgecolor='#2D3748')
    
    fig.tight_layout()
    return fig


def make_widgetco_network_fig(crash_vals=None, title="Widgetco Proje Ağı"):
    """Widgetco 5-düğümlü ağ grafiği"""
    fig, ax = plt.subplots(figsize=(9, 4))
    ax.set_xlim(-0.5, 7.5)
    ax.set_ylim(-0.5, 2.8)
    ax.set_title(title, fontsize=12, fontweight='bold', color='#E8EAF0', pad=8)
    ax.set_axis_off()
    
    nodes = {1:(0.5,1.4), 2:(2.5,2.2), 3:(2.5,0.6), 4:(4.5,2.2), 5:(6.5,1.4)}
    
    acts_data = {
        (1,2): {'name':'A', 'dur':6,  'crash': crash_vals.get((1,2),0) if crash_vals else 0, 'crit':True},
        (1,3): {'name':'B', 'dur':9,  'crash': crash_vals.get((1,3),0) if crash_vals else 0, 'crit':False},
        (2,3): {'name':'C', 'dur':8,  'crash': crash_vals.get((2,3),0) if crash_vals else 0, 'crit':False},
        (2,4): {'name':'D', 'dur':7,  'crash': crash_vals.get((2,4),0) if crash_vals else 0, 'crit':True},
        (3,5): {'name':'E', 'dur':5,  'crash': crash_vals.get((3,5),0) if crash_vals else 0, 'crit':False},
        (4,5): {'name':'F', 'dur':12, 'crash': crash_vals.get((4,5),0) if crash_vals else 0, 'crit':True},
    }
    
    for (src, dst), d in acts_data.items():
        x1,y1 = nodes[src]; x2,y2 = nodes[dst]
        eff = d['dur'] - d['crash']
        color = '#EF4444' if d['crit'] else '#4F8EF7'
        lw    = 2.5 if d['crit'] else 1.5
        ls    = '-' if d['crit'] else '--'
        ax.annotate('', xy=(x2,y2), xytext=(x1,y1),
                    arrowprops=dict(arrowstyle='->', color=color, lw=lw,
                                   linestyle=ls, mutation_scale=16,
                                   shrinkA=16, shrinkB=16))
        mx,my = (x1+x2)/2, (y1+y2)/2+0.18
        crash_str = f" (↓{d['crash']})" if d['crash'] > 0 else ''
        ax.text(mx, my, f"{d['name']}={eff}d{crash_str}", ha='center', va='bottom',
                fontsize=8.5, fontweight='bold',
                color='#FFD700' if d['crit'] else '#93C5FD',
                bbox=dict(boxstyle='round,pad=0.2', fc='#0D1321', alpha=0.85, ec='none'))
    
    crit_nodes = {1,2,4,5}
    for nid,(x,y) in nodes.items():
        fc = '#EF4444' if nid in crit_nodes else '#4F8EF7'
        ec = '#FCA5A5' if nid in crit_nodes else '#BFDBFE'
        c = plt.Circle((x,y), 0.19, color=fc, zorder=5, ec=ec, lw=1.5)
        ax.add_patch(c)
        ax.text(x, y, str(nid), ha='center', va='center',
                fontsize=12, fontweight='bold', color='white', zorder=6)
    
    fig.tight_layout()
    return fig


def make_algo_radar_fig():
    cats = ['Çözüm\nKalitesi', 'Hız', 'Parametre\nKolaylığı',
            'Ölçekle-\nnebilirlik', 'Uygulama\nUyumu']
    N = len(cats)
    angles = [n / float(N) * 2 * math.pi for n in range(N)]
    angles += angles[:1]
    
    vns = [90, 82, 95, 88, 92]; vns += vns[:1]
    sa  = [78, 70, 60, 75, 72]; sa  += sa[:1]
    ga  = [82, 55, 50, 85, 70]; ga  += ga[:1]
    
    fig, ax = plt.subplots(figsize=(5.5, 5), subplot_kw=dict(polar=True))
    
    ax.set_facecolor('#141A2E')
    ax.spines['polar'].set_color('#2D3748')
    ax.set_xticks(angles[:-1])
    ax.set_xticklabels(cats, size=9, color='#9BA3B8')
    ax.set_yticks([25, 50, 75, 100])
    ax.set_yticklabels(['25','50','75','100'], size=7, color='#4B5563')
    ax.set_ylim(0, 100)
    ax.grid(color='#1E2640', linewidth=1)
    
    for data, color, label, lw in [
        (vns, '#4F8EF7', 'VNS ★', 2.5),
        (sa,  '#EF4444', 'SA',    1.5),
        (ga,  '#10B981', 'GA',    1.5),
    ]:
        ax.plot(angles, data, color=color, lw=lw, label=label)
        ax.fill(angles, data, color=color, alpha=0.08)
    
    ax.legend(loc='upper right', bbox_to_anchor=(1.35, 1.1),
              fontsize=9.5, facecolor='#0D1321', labelcolor='#C9D1D9',
              edgecolor='#2D3748', framealpha=0.9)
    ax.set_title('Algoritma Performans Karşılaştırması',
                 pad=20, fontsize=11, fontweight='bold', color='#E8EAF0')
    fig.tight_layout()
    return fig


def make_convergence_fig():
    iters = list(range(9))
    vns_h = [450, 300, 300, 100, 100, 100, 100, 100, 100]
    sa_h  = [450, 400, 360, 300, 270, 250, 250, 250, 250]
    
    fig, axes = plt.subplots(1, 2, figsize=(11, 4))
    
    ax = axes[0]
    ax.plot(iters, vns_h, 'o-', color='#6C63FF', lw=2.5, markersize=6,
            markerfacecolor='#6C63FF', label='VNS')
    ax.plot(iters, sa_h,  's--', color='#EF4444', lw=1.8, markersize=4,
            markerfacecolor='#EF4444', label='SA')
    ax.axhline(100, color='#FFD700', ls=':', lw=1.5, label='Optimal ($100)')
    ax.set_xlabel('İterasyon', fontsize=10)
    ax.set_ylabel('Maliyet ($)', fontsize=10)
    ax.set_title('Yakınsama Grafiği', fontsize=11, fontweight='bold', color='#E8EAF0')
    ax.legend(fontsize=9, facecolor='#0D1321', labelcolor='#C9D1D9',
              edgecolor='#2D3748', framealpha=0.9)
    ax.set_ylim(0, 520)
    ax.grid(True, alpha=0.4)
    ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda v,_: f'${int(v)}'))
    
    ax2 = axes[1]
    algos  = ['LP\n(Referans)', 'VNS', 'SA']
    costs  = [100, 100, 250]
    colors = ['#10B981', '#6C63FF', '#EF4444']
    bars = ax2.bar(algos, costs, color=colors, alpha=0.85,
                   edgecolor='#2D3748', linewidth=1, width=0.5, zorder=3)
    ax2.axhline(100, color='#FFD700', ls='--', lw=1.2, zorder=4)
    for bar, c in zip(bars, costs):
        ax2.text(bar.get_x()+bar.get_width()/2, c+8, f'${c}',
                 ha='center', va='bottom', fontsize=11,
                 fontweight='bold', color='white', zorder=5)
    ax2.set_ylabel('Final Maliyet ($)', fontsize=10)
    ax2.set_title('Final Maliyet Karşılaştırması', fontsize=11,
                  fontweight='bold', color='#E8EAF0')
    ax2.set_ylim(0, 320)
    ax2.grid(axis='y', alpha=0.4, zorder=1)
    ax2.yaxis.set_major_formatter(plt.FuncFormatter(lambda v,_: f'${int(v)}'))
    
    fig.tight_layout(pad=2)
    return fig


def make_vns_flowchart_fig():
    """VNS akış diyagramı"""
    fig, ax = plt.subplots(figsize=(5, 7.5))
    ax.set_xlim(0, 6); ax.set_ylim(0, 10)
    ax.set_axis_off()
    
    phases = [
        (1, 9.2, 'Başlangıç Çözümü s₀',     '#4F8EF7', '#1E3A5F'),
        (2, 7.6, 'Shake: s\' ∈ Nₖ(s)',       '#F59E0B', '#3D2A00'),
        (3, 6.0, 'Local Search: s\'\' = LS(s\')', '#8B5CF6', '#2E1A5F'),
        (4, 4.4, 'f(s\'\') < f(s)?',          '#10B981', '#063B2A'),
        (5, 2.8, 'k > kmax?',                '#EF4444', '#3D0A0A'),
        (6, 1.2, 'Dur → Çözüm: s',           '#10B981', '#063B2A'),
    ]
    
    for num, y, text, border_c, fill_c in phases:
        # Kutu
        fancy = mpatches.FancyBboxPatch((0.4, y-0.5), 5.2, 0.95,
                                         boxstyle="round,pad=0.05",
                                         facecolor=fill_c, edgecolor=border_c,
                                         linewidth=2, zorder=2)
        ax.add_patch(fancy)
        ax.text(0.75, y+0.02, f"{num}", ha='center', va='center',
                fontsize=11, fontweight='bold', color=border_c, zorder=3)
        ax.text(3.0, y+0.02, text, ha='center', va='center',
                fontsize=9.5, color='#E8EAF0', zorder=3, fontweight='bold')
    
    # Oklar
    for y_from, y_to in [(8.5,8.1), (6.9,6.5), (5.3,4.9), (3.7,3.3), (2.1,1.7)]:
        ax.annotate('', xy=(3,y_to), xytext=(3,y_from),
                    arrowprops=dict(arrowstyle='->', color='#4B5563', lw=1.5))
    
    # Geri döngü okları
    ax.annotate('', xy=(0.4, 6.25), xytext=(0.1, 3.65),
                arrowprops=dict(arrowstyle='->', color='#10B981', lw=1.5,
                                connectionstyle='arc3,rad=0'))
    ax.text(-0.05, 5.0, 'EVET\ns←s\'\'\nk←1', ha='center', va='center',
            fontsize=7.5, color='#10B981', fontweight='bold')
    
    ax.annotate('', xy=(5.6, 6.25), xytext=(5.6, 3.65),
                arrowprops=dict(arrowstyle='->', color='#EF4444', lw=1.5,
                                connectionstyle='arc3,rad=0'))
    ax.text(6.1, 5.0, 'HAYIR\nk←k+1', ha='center', va='center',
            fontsize=7.5, color='#EF4444', fontweight='bold')
    
    ax.annotate('', xy=(0.4, 7.85), xytext=(0.1, 2.55),
                arrowprops=dict(arrowstyle='->', color='#F59E0B', lw=1.3,
                                connectionstyle='arc3,rad=-0.5'))
    ax.text(-0.3, 5.5, 'HAYIR\nk←1\niter++', ha='center', va='center',
            fontsize=7, color='#F59E0B', fontweight='bold')
    
    ax.set_title('VNS Algoritması Akış Diyagramı',
                 fontsize=12, fontweight='bold', color='#E8EAF0', pad=6)
    fig.tight_layout()
    return fig


def make_complexity_map_fig():
    """P/NP/NP-Hard iç içe halkalar"""
    fig, ax = plt.subplots(figsize=(6, 5))
    ax.set_xlim(-4, 4); ax.set_ylim(-3.5, 3.5)
    ax.set_axis_off()
    ax.set_title('Optimizasyon Problem Sınıfları', fontsize=12,
                 fontweight='bold', color='#E8EAF0', pad=8)
    
    circles = [
        (3.2, '#EF4444', 0.08, 'NP-Hard\nMulti-Resource RCPSP'),
        (2.2, '#4F8EF7', 0.12, 'NP\nRCPSP (Kaynak Kısıtlı)'),
        (1.2, '#10B981', 0.18, 'P\nCPM / LP Crashing'),
    ]
    
    for r, color, alpha, label in circles:
        c = plt.Circle((0, 0), r, color=color, alpha=alpha, zorder=2)
        c2 = plt.Circle((0, 0), r, color=color, fill=False, lw=2, zorder=3)
        ax.add_patch(c)
        ax.add_patch(c2)
        lines = label.split('\n')
        ax.text(0, r-0.3, lines[0], ha='center', va='top',
                fontsize=10, fontweight='bold', color=color, zorder=4)
        ax.text(0, r-0.7, lines[1], ha='center', va='top',
                fontsize=8, color='#9BA3B8', zorder=4)
    
    # VNS oku
    ax.annotate('VNS\n(Tüm Sınıflar)', xy=(2.5, 1.0), xytext=(3.2, 2.4),
                fontsize=9, fontweight='bold', color='#F59E0B',
                ha='center', va='center',
                arrowprops=dict(arrowstyle='->', color='#F59E0B', lw=1.5),
                zorder=5)
    
    fig.tight_layout()
    return fig


def make_neighborhood_fig():
    """Komşuluk yapıları görselleştirmesi"""
    fig, axes = plt.subplots(1, 4, figsize=(12, 3.5))
    
    examples = [
        ('N₁: 1-Swap', '#4F8EF7',
         'Tek aktivite\nsüresi ±1 değişir',
         [6, 7, 8, 12, 5], [6, 8, 8, 12, 5]),  # D ±1
        ('N₂: Path-Shift', '#8B5CF6',
         'Kritik yol üzeri\naktivite seçilir',
         [6, 7, 8, 12, 5], [6, 7, 8, 11, 5]),  # F -1
        ('N₃: 2-Swap', '#10B981',
         'İki aktivite\neş zamanlı değişir',
         [6, 7, 8, 12, 5], [5, 7, 7, 12, 5]),  # A-1, C-1
        ('N₄: Multi-Swap', '#F59E0B',
         'k aktivite\nbirden değişir',
         [6, 7, 8, 12, 5], [5, 6, 7, 11, 4]),
    ]
    
    labels = ['A', 'B', 'C', 'D', 'E']
    
    for ax, (title, color, desc, before, after) in zip(axes, examples):
        x = np.arange(len(labels))
        w = 0.35
        ax.bar(x - w/2, before, w, color='#2D3748', edgecolor='#4B5563',
               label='Önceki', alpha=0.8, zorder=3)
        ax.bar(x + w/2, after,  w, color=color,    edgecolor=color,
               label='Sonraki', alpha=0.85, zorder=3)
        ax.set_title(title, fontsize=9.5, fontweight='bold', color=color, pad=4)
        ax.set_xticks(x); ax.set_xticklabels(labels, fontsize=8)
        ax.set_ylabel('Süre (gün)', fontsize=7.5)
        ax.set_ylim(0, 16)
        ax.grid(axis='y', alpha=0.4, zorder=1)
        ax.text(0.5, -0.28, desc, transform=ax.transAxes,
                ha='center', va='top', fontsize=7.5, color='#9BA3B8')
    
    fig.suptitle('VNS Komşuluk Yapıları (N₁ → N₄)', fontsize=11,
                 fontweight='bold', color='#E8EAF0', y=1.02)
    fig.tight_layout(pad=1.5)
    return fig


def make_et_lt_table_fig():
    """ET/LT/TF tablosu görselleştirmesi"""
    fig, axes = plt.subplots(1, 2, figsize=(11, 4))
    
    # ET/LT hesapları
    ax = axes[0]
    ax.set_axis_off()
    ax.set_title('İleri Geçiş (ET) — Geri Geçiş (LT)', fontsize=11,
                 fontweight='bold', color='#E8EAF0', pad=6)
    
    et_steps = [
        ("ET(1) = 0", '#10B981'),
        ("ET(2) = 0 + 6 = 6", '#4F8EF7'),
        ("ET(3) = max[0+9, 6+8] = 14", '#4F8EF7'),
        ("ET(4) = 6 + 7 = 13", '#4F8EF7'),
        ("ET(5) = max[14+5, 13+12] = 25 ✓", '#F59E0B'),
    ]
    lt_steps = [
        ("LT(5) = 25", '#F59E0B'),
        ("LT(4) = 25 − 12 = 13", '#4F8EF7'),
        ("LT(3) = 25 − 5 = 20", '#4F8EF7'),
        ("LT(2) = min[20−8, 13−7] = 6", '#4F8EF7'),
        ("LT(1) = min[6−6, 20−9] = 0 ✓", '#10B981'),
    ]
    
    for i, (txt, col) in enumerate(et_steps):
        y = 0.82 - i * 0.17
        ax.text(0.03, y, txt, transform=ax.transAxes, fontsize=9.5,
                color=col, va='center', family='monospace',
                bbox=dict(boxstyle='round,pad=0.3', fc='#141A2E',
                          ec=col, alpha=0.85, lw=0.8))
    
    ax2 = axes[1]
    ax2.set_axis_off()
    ax2.set_title('Total Float = LT(j) − ET(i) − t(i,j)', fontsize=11,
                  fontweight='bold', color='#E8EAF0', pad=6)
    
    rows = [
        ('A(1,2)', '0', '6',  '6',  '0', '✓ KRİTİK'),
        ('B(1,3)', '0', '20', '9',  '11',''),
        ('C(2,3)', '6', '20', '8',  '6', ''),
        ('D(2,4)', '6', '13', '7',  '0', '✓ KRİTİK'),
        ('E(3,5)', '14','25', '5',  '6', ''),
        ('F(4,5)', '13','25', '12', '0', '✓ KRİTİK'),
    ]
    
    col_labels = ['Aktivite', 'ET(i)', 'LT(j)', 't', 'TF', 'Durum']
    col_x = [0.0, 0.22, 0.35, 0.47, 0.57, 0.67]
    header_y = 0.90
    
    for cx, lbl in zip(col_x, col_labels):
        ax2.text(cx, header_y, lbl, transform=ax2.transAxes, fontsize=8.5,
                 fontweight='bold', color='#4F8EF7', va='center')
    
    ax2.axhline(0.85, color='#2D3748', lw=1, xmin=0, xmax=1)
    
    for i, row in enumerate(rows):
        y = 0.78 - i * 0.12
        is_crit = '✓' in row[-1]
        for cx, val in zip(col_x, row):
            color = '#FCA5A5' if is_crit and val != '' else '#C9D1D9'
            if '✓' in val: color = '#EF4444'
            ax2.text(cx, y, val, transform=ax2.transAxes, fontsize=8.5,
                     color=color, va='center', family='monospace',
                     fontweight='bold' if is_crit else 'normal')
        if is_crit:
            ax2.axhspan(y-0.05, y+0.07, xmin=0, xmax=1,
                        color='#EF4444', alpha=0.07, transform=ax2.transAxes)
    
    fig.tight_layout()
    return fig


def make_python_output_fig():
    """Python çıktı terminali simülasyonu"""
    fig, axes = plt.subplots(1, 2, figsize=(12, 5))
    
    # Terminal görünümü
    ax = axes[0]
    ax.set_facecolor('#0D1117')
    ax.set_xlim(0,1); ax.set_ylim(0,1)
    ax.set_axis_off()
    
    lines = [
        ("$ python3 vns_project_network.py", '#10B981', 9),
        ("", '', 0),
        ("══════════════════════════════", '#4ECDC4', 8),
        ("  VNS — Proje Ağı Optimizasyonu", '#4ECDC4', 8.5),
        ("══════════════════════════════", '#4ECDC4', 8),
        ("", '', 0),
        ("📌 Başlangıç maliyeti: $450", '#9BA3B8', 8.5),
        ("  ✓ İter  1 | k=1 | $300", '#9BA3B8', 8.5),
        ("  ✓ İter  2 | k=1 | $100 ← optimal", '#F59E0B', 8.5),
        ("  İter 3-6 | k=2→4 | iyileşme yok", '#6B7280', 8),
        ("", '', 0),
        ("✅ Optimal çözüm bulundu!", '#10B981', 9),
        ("", '', 0),
        ("  F(4→5): 1 gün kısaltma → 11 gün ★", '#F59E0B', 8.5),
        ("  Diğerleri: değişmedi", '#6B7280', 8),
        ("", '', 0),
        ("💰 Min Maliyet : $100", '#E8EAF0', 9),
        ("📅 Proje Süresi: 25 gün ✓", '#E8EAF0', 9),
        ("⏱  VNS Süresi  : 23 ms", '#E8EAF0', 9),
    ]
    
    total = len(lines)
    for i, (txt, color, fs) in enumerate(lines):
        if txt:
            y = 0.97 - i * (0.95 / total)
            ax.text(0.03, y, txt, transform=ax.transAxes, fontsize=fs,
                    color=color, va='top', family='monospace')
    
    ax.set_title('Terminal Çıktısı', fontsize=10, fontweight='bold',
                 color='#E8EAF0', pad=4)
    
    # Yakınsama grafiği
    ax2 = axes[1]
    iters = list(range(8))
    vns_h = [450, 300, 100, 100, 100, 100, 100, 100]
    sa_h  = [450, 400, 350, 310, 280, 260, 255, 250]
    
    ax2.plot(iters, vns_h, 'o-', color='#6C63FF', lw=2.5, markersize=7,
             markerfacecolor='#6C63FF', label='VNS', zorder=4)
    ax2.plot(iters, sa_h, 's--', color='#EF4444', lw=1.8, markersize=4,
             markerfacecolor='#EF4444', label='SA', zorder=3)
    ax2.axhline(100, color='#FFD700', ls=':', lw=1.5, label='Optimal ($100)', zorder=2)
    ax2.fill_between(iters, vns_h, 100, alpha=0.08, color='#6C63FF', zorder=1)
    ax2.set_xlabel('İterasyon', fontsize=9)
    ax2.set_ylabel('Maliyet ($)', fontsize=9)
    ax2.set_title('VNS Yakınsama Grafiği', fontsize=10,
                  fontweight='bold', color='#E8EAF0')
    ax2.legend(fontsize=8.5, facecolor='#0D1321', labelcolor='#C9D1D9',
               edgecolor='#2D3748', framealpha=0.9)
    ax2.set_ylim(0, 520)
    ax2.grid(True, alpha=0.4, zorder=0)
    ax2.yaxis.set_major_formatter(plt.FuncFormatter(lambda v,_: f'${int(v)}'))
    
    fig.tight_layout()
    return fig


# ═══════════════════════════════════════════════════════════
# SLAYT OLUŞTURMA
# ═══════════════════════════════════════════════════════════

def build_slide_0_cover(prs):
    """Kapak slaytı"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    set_bg(slide)
    
    # Sol gradient blok
    add_rect(slide,
        Inches(0), Inches(0), Inches(13.33), Inches(7.5),
        fill_color=C_BG
    )
    
    # Üst dekoratif çizgi
    add_rect(slide,
        Inches(0), Inches(0), SLIDE_W, Inches(0.08),
        fill_color=C_BLUE
    )
    
    # Sağ dekoratif panel
    add_rect(slide,
        Inches(8.6), Inches(0.08), Inches(4.73), Inches(7.42),
        fill_color=C_ACCENT, line_color=C_BLUE, line_width=Pt(0.5)
    )
    
    # Badge
    badge = add_rect(slide,
        Inches(0.5), Inches(0.9), Inches(4.5), Inches(0.38),
        fill_color=rgb(0x1E,0x3A,0x5F), line_color=C_BLUE, line_width=Pt(1)
    )
    add_textbox(slide, "⬡  Yöneylem Araştırması — Network Models  ⬡",
        Inches(0.5), Inches(0.9), Inches(4.5), Inches(0.38),
        font_size=Pt(9), bold=True, color=C_BLUE, align=PP_ALIGN.CENTER
    )
    
    # Ana başlık
    add_textbox(slide, "Proje Ağı\nÇizimi & Optimizasyonu",
        Inches(0.5), Inches(1.5), Inches(7.8), Inches(2.0),
        font_size=Pt(40), bold=True, color=C_WHITE,
        align=PP_ALIGN.LEFT, font_name='Calibri'
    )
    
    # Alt başlık
    add_textbox(slide,
        "Variable Neighborhood Search (VNS) Algoritması ile\nCPM / PERT Ağ Problemlerinin Çözümü",
        Inches(0.5), Inches(3.55), Inches(7.8), Inches(0.9),
        font_size=Pt(15), color=C_GRAY, align=PP_ALIGN.LEFT
    )
    
    # Tag'ler (renkli kutular)
    tags = [
        ("Drawing a Project Network", C_BLUE,   rgb(0x1E,0x3A,0x5F)),
        ("VNS Algorithm",             C_PURPLE,  rgb(0x2E,0x1A,0x5F)),
        ("Critical Path Method",       C_GREEN,   rgb(0x06,0x3B,0x2A)),
        ("Combinatorial Optimization", C_ORANGE,  rgb(0x3D,0x2A,0x00)),
    ]
    
    tx = 0.5
    for tag_text, tc, bg in tags:
        tw = Inches(len(tag_text) * 0.085 + 0.3)
        add_rect(slide,
            Inches(tx), Inches(4.65), tw, Inches(0.32),
            fill_color=bg, line_color=tc, line_width=Pt(0.8)
        )
        add_textbox(slide, tag_text,
            Inches(tx), Inches(4.65), tw, Inches(0.32),
            font_size=Pt(9), bold=True, color=tc, align=PP_ALIGN.CENTER
        )
        tx += tw.inches + 0.15
    
    # Meta bilgiler
    add_textbox(slide, "📚  Operations Research — Chapter 8: Network Models",
        Inches(0.5), Inches(5.2), Inches(7.5), Inches(0.35),
        font_size=Pt(11), color=C_GRAY
    )
    add_textbox(slide, "🎯  Section 8.4 — CPM & PERT | VNS Tabanlı Optimizasyon",
        Inches(0.5), Inches(5.55), Inches(7.5), Inches(0.35),
        font_size=Pt(11), color=C_GRAY
    )
    
    # Sağ panel — ağ figürü
    net_fig = make_widgetco_network_fig(title="Örnek Proje Ağı")
    buf = fig_to_image(net_fig)
    slide.shapes.add_picture(buf, Inches(8.7), Inches(0.5),
                              Inches(4.4), Inches(3.2))
    
    # Sağ panel — VNS özet kutuları
    box_data = [
        ("5", "Düğüm",       C_BLUE),
        ("6", "Aktivite",     C_PURPLE),
        ("25", "Deadline (gün)", C_GREEN),
        ("$100", "Min. Maliyet", C_ORANGE),
    ]
    for i, (val, lbl, col) in enumerate(box_data):
        bx = 8.75 + (i % 2) * 2.25
        by = 3.9  + (i // 2) * 1.4
        add_rect(slide,
            Inches(bx), Inches(by), Inches(2.0), Inches(1.1),
            fill_color=C_BG, line_color=col, line_width=Pt(1.2)
        )
        add_textbox(slide, val,
            Inches(bx), Inches(by+0.1), Inches(2.0), Inches(0.55),
            font_size=Pt(22), bold=True, color=col, align=PP_ALIGN.CENTER
        )
        add_textbox(slide, lbl,
            Inches(bx), Inches(by+0.62), Inches(2.0), Inches(0.3),
            font_size=Pt(9), color=C_GRAY, align=PP_ALIGN.CENTER
        )
    
    # Alt çizgi
    add_rect(slide,
        Inches(0), Inches(7.35), SLIDE_W, Inches(0.15),
        fill_color=C_ACCENT
    )
    add_rect(slide,
        Inches(0), Inches(7.35), Inches(5), Inches(0.08),
        fill_color=C_BLUE
    )


def build_slide_1_intro(prs):
    """Slayt 1 — Proje Ağı Nedir?"""
    slide = add_slide_header(prs,
        "Proje Ağı Nedir?",
        "Drawing a Project Network — Tanım, Amaç ve Günlük Hayat Örnekleri",
        "01"
    )
    
    # Sol kart: Tanım
    add_card(slide, Inches(0.3), Inches(1.4), Inches(4.1), Inches(3.2),
             title="🗺️  Tanım")
    
    add_textbox(slide,
        "Bir Proje Ağı, projedeki faaliyetleri ve bu "
        "faaliyetler arasındaki öncelik/bağımlılık ilişkilerini "
        "görsel olarak temsil eden yönlü bir grafiktir.",
        Inches(0.45), Inches(1.95), Inches(3.8), Inches(1.0),
        font_size=Pt(10.5), color=C_GRAY
    )
    
    items_def = [
        "⬡  Düğüm (Node): Olaylar / kilometre taşları",
        "➡️  Yay (Arc): Aktiviteler ve süreleri",
        "🚦  Kaynak/Hedef: Başlangıç ve bitiş",
    ]
    add_bullet_list(slide, items_def, Inches(0.45), Inches(2.9),
                    Inches(3.8), Inches(1.2), font_size=Pt(10), line_spacing=Inches(0.32))
    
    # Mavi info kutusu
    add_rect(slide, Inches(0.35), Inches(4.0), Inches(4.0), Inches(0.52),
             fill_color=rgb(0x1E,0x3A,0x5F), line_color=C_BLUE, line_width=Pt(0.8))
    add_textbox(slide,
        "Kural: (i,j), düğüm i bitmeden başlayamaz;\n"
        "düğüm j ise aktivite (i,j) bitmeden gerçekleşemez.",
        Inches(0.45), Inches(3.98), Inches(3.85), Inches(0.56),
        font_size=Pt(9), color=rgb(0x93,0xC5,0xFD)
    )
    
    # Orta kart: Ne zaman?
    add_card(slide, Inches(4.6), Inches(1.4), Inches(3.9), Inches(3.2),
             title="🎯  Ne Zaman Kullanılır?")
    
    use_cases = [
        ("🏗️", "İnşaat Projeleri", "Temel, duvarlar, çatı — sıralama kritik"),
        ("💻", "Yazılım Geliştirme", "Backend bitmeden frontend test edilemez"),
        ("🎬", "Film Prodüksiyonu", "Senaryo → Çekim → Kurgu → Dağıtım"),
        ("🚀", "Uzay Misyonları", "NASA projelerinde bağımlılık yönetimi"),
    ]
    
    for i, (icon, title, desc) in enumerate(use_cases):
        by = Inches(1.95 + i * 0.7)
        add_rect(slide, Inches(4.7), by, Inches(3.7), Inches(0.58),
                 fill_color=C_ACCENT, line_color=rgb(0x2D,0x37,0x48), line_width=Pt(0.5))
        add_textbox(slide, icon, Inches(4.75), by, Inches(0.45), Inches(0.55),
                    font_size=Pt(16), align=PP_ALIGN.CENTER)
        add_textbox(slide, title, Inches(5.25), by+Inches(0.02),
                    Inches(3.1), Inches(0.28),
                    font_size=Pt(10.5), bold=True, color=C_WHITE)
        add_textbox(slide, desc, Inches(5.25), by+Inches(0.28),
                    Inches(3.1), Inches(0.24),
                    font_size=Pt(9), color=C_GRAY)
    
    # Ağ figürü (tam genişlik)
    net_fig = make_project_network_fig()
    buf = fig_to_image(net_fig)
    slide.shapes.add_picture(buf, Inches(8.65), Inches(1.35),
                              Inches(4.5), Inches(3.3))
    
    # Alt kavram hapları
    concepts = ["ET(i) Erken Zaman", "LT(i) Geç Zaman",
                "TF(i,j) Total Float", "FF(i,j) Free Float",
                "Critical Path (TF=0)"]
    cx_list = [0.3, 2.85, 5.4, 7.95, 10.5]
    for lbl, cx in zip(concepts, cx_list):
        parts = lbl.split(' ', 1)
        add_rect(slide, Inches(cx), Inches(4.88), Inches(2.4), Inches(0.6),
                 fill_color=C_CARD, line_color=C_BLUE if 'Critical' in lbl else rgb(0x2D,0x37,0x48),
                 line_width=Pt(1 if 'Critical' in lbl else 0.5))
        add_textbox(slide, parts[0], Inches(cx), Inches(4.88), Inches(2.4), Inches(0.32),
                    font_size=Pt(11.5), bold=True,
                    color=C_BLUE if 'Critical' in lbl else C_CYAN, align=PP_ALIGN.CENTER,
                    font_name='Courier New')
        add_textbox(slide, parts[1] if len(parts)>1 else '',
                    Inches(cx), Inches(5.2), Inches(2.4), Inches(0.26),
                    font_size=Pt(8.5), color=C_DGRAY, align=PP_ALIGN.CENTER)
    
    # Tablo
    add_textbox(slide, "Aktivite Tablosu — Ev İnşaatı",
        Inches(0.3), Inches(5.65), Inches(8.0), Inches(0.3),
        font_size=Pt(10), bold=True, color=C_BLUE
    )
    
    table_data = [
        ["Aktivite", "Açıklama",       "Önceki", "Süre", "Durum"],
        ["A (1→2)", "Temel atma",       "—",      "4 gün", "KRİTİK"],
        ["B (2→3)", "Duvarlar & tavan", "A",      "10 gün","KRİTİK"],
        ["C (2→4)", "Çatı",             "A",      "6 gün", "Float=4"],
        ["D (3→5)", "Elektrik tesisatı","B",      "4 gün", "KRİTİK"],
        ["F (5→6)", "Boya",             "D,E",   "3 gün", "KRİTİK"],
    ]
    
    col_widths = [1.4, 2.0, 0.9, 0.9, 1.1]
    row_h = Inches(0.26)
    hdr_colors = [C_CARD, C_CARD, C_CARD, C_CARD, C_CARD]
    
    for ri, row in enumerate(table_data):
        cx = 0.3
        for ci, (cell, cw) in enumerate(zip(row, col_widths)):
            is_header = ri == 0
            is_crit   = row[-1] == 'KRİTİK' and not is_header
            bg = rgb(0x1E,0x3A,0x5F) if is_header else (
                 rgb(0x3D,0x0A,0x0A) if is_crit else C_CARD
            )
            fc = C_BLUE if is_header else (rgb(0xFC,0xA5,0xA5) if is_crit else C_GRAY)
            add_rect(slide,
                Inches(cx), Inches(5.95 + ri*0.27), Inches(cw), row_h,
                fill_color=bg, line_color=rgb(0x2D,0x37,0x48), line_width=Pt(0.4)
            )
            add_textbox(slide, cell,
                Inches(cx+0.05), Inches(5.95 + ri*0.27), Inches(cw-0.1), row_h,
                font_size=Pt(8.5), bold=is_header, color=fc
            )
            cx += cw


def build_slide_2_formulation(prs):
    """Slayt 2 — Matematiksel Formülasyon"""
    slide = add_slide_header(prs,
        "Matematiksel Formülasyon",
        "VNS Tabanlı Proje Ağı Optimizasyonu — Karar Değişkenleri, Amaç Fonksiyonu ve Kısıtlar",
        "02"
    )
    
    # Karar Değişkenleri Kartı
    add_card(slide, Inches(0.3), Inches(1.4), Inches(4.2), Inches(2.7),
             title="📐  Karar Değişkenleri", title_color=C_BLUE)
    
    vars_data = [
        ("xⱼ",    "Düğüm j'nin gerçekleşme zamanı"),
        ("tᵢⱼ",   "Aktivite (i,j)'nin normal süresi"),
        ("dᵢⱼ",   "Crash miktarı — azalma değeri"),
        ("cᵢⱼ",   "Birim crash maliyeti ($/gün)"),
        ("Δᵢⱼ",   "Maksimum kısaltma sınırı"),
    ]
    
    for i, (sym, desc) in enumerate(vars_data):
        by = Inches(1.9 + i * 0.42)
        add_rect(slide, Inches(0.4), by, Inches(4.0), Inches(0.37),
                 fill_color=C_ACCENT, line_color=rgb(0x2D,0x37,0x48), line_width=Pt(0.4))
        add_textbox(slide, sym,
            Inches(0.45), by, Inches(0.85), Inches(0.37),
            font_size=Pt(12), bold=True, color=C_CYAN,
            font_name='Courier New', align=PP_ALIGN.CENTER
        )
        add_textbox(slide, f"= {desc}",
            Inches(1.35), by, Inches(3.1), Inches(0.37),
            font_size=Pt(9.5), color=C_GRAY
        )
    
    # Amaç Fonksiyonu Kartı
    add_card(slide, Inches(4.65), Inches(1.4), Inches(4.5), Inches(2.7),
             title="🎯  Amaç Fonksiyonları", title_color=C_PURPLE)
    
    obj_items = [
        ("① Süreyi Minimize Et:", "min z = xₙ − x₁", C_ORANGE),
        ("② Crash Maliyetini Min.:", "min z = Σ cᵢⱼ · dᵢⱼ", C_PURPLE),
        ("③ VNS Genel Formu:", "min f(s)  s.t.  xₙ ≤ T", C_BLUE),
    ]
    
    for i, (lbl, formula, col) in enumerate(obj_items):
        by = Inches(1.9 + i * 0.82)
        add_textbox(slide, lbl,
            Inches(4.8), by, Inches(4.2), Inches(0.28),
            font_size=Pt(9.5), bold=True, color=C_GRAY
        )
        add_rect(slide, Inches(4.8), by+Inches(0.3), Inches(4.2), Inches(0.4),
                 fill_color=C_BG, line_color=col, line_width=Pt(1))
        add_textbox(slide, formula,
            Inches(4.85), by+Inches(0.3), Inches(4.2), Inches(0.4),
            font_size=Pt(13), bold=True, color=col,
            font_name='Courier New', align=PP_ALIGN.CENTER
        )
    
    # ET/LT formülleri (sağ)
    add_card(slide, Inches(9.3), Inches(1.4), Inches(3.8), Inches(2.7),
             title="⏱️  ET / LT Formülleri", title_color=C_GREEN)
    
    formulas = [
        ("İleri Geçiş:", "ET(1) = 0", C_GREEN),
        ("", "ET(j) = max [ET(i) + tᵢⱼ]", C_GREEN),
        ("Geri Geçiş:", "LT(n) = ET(n)", rgb(0xFC,0xA5,0xA5)),
        ("", "LT(i) = min [LT(j) − tᵢⱼ]", rgb(0xFC,0xA5,0xA5)),
    ]
    
    for i, (lbl, f, col) in enumerate(formulas):
        by = Inches(1.9 + i * 0.6)
        if lbl:
            add_textbox(slide, lbl, Inches(9.4), by, Inches(3.6), Inches(0.25),
                        font_size=Pt(8.5), bold=True, color=C_GRAY)
        add_textbox(slide, f, Inches(9.4), by+Inches(0.25 if lbl else 0),
                    Inches(3.6), Inches(0.3),
                    font_size=Pt(10), bold=True, color=col, font_name='Courier New')
    
    # Kısıtlar bölümü
    add_textbox(slide, "🔒  Kısıtlar (Constraints)",
        Inches(0.3), Inches(4.3), Inches(12.7), Inches(0.35),
        font_size=Pt(13), bold=True, color=C_GREEN
    )
    
    constraints = [
        ("① Öncelik", "xⱼ ≥ xᵢ + tᵢⱼ − dᵢⱼ  ∀(i,j)∈A",
         "Her aktivite, önceki düğüm bitmeden başlayamaz", C_BLUE),
        ("② Crash Sınırı", "0 ≤ dᵢⱼ ≤ Δᵢⱼ  ∀(i,j)∈A",
         "Maksimum kısaltma aşılamaz", C_ORANGE),
        ("③ Başlangıç", "x₁ = 0",
         "İlk düğüm 0 anında gerçekleşir", C_GREEN),
        ("④ Deadline", "xₙ ≤ T_deadline",
         "Proje belirlenen süre içinde bitmeli", rgb(0xFC,0xA5,0xA5)),
        ("⑤ Non-neg.", "xⱼ ≥ 0  ∀j∈N",
         "Tüm zamanlar ≥ 0", C_GRAY),
        ("⑥ VNS Komşuluk", "Nₖ(s) = {s' : dist(s,s') ≤ k}",
         "k-komşuluk yapısı içinde arama", C_PURPLE),
    ]
    
    cols = [0.3, 4.55, 8.8]
    for idx, (title, formula, desc, col) in enumerate(constraints):
        cx = cols[idx % 3]
        row = idx // 3
        by = 4.75 + row * 1.3
        
        add_rect(slide, Inches(cx), Inches(by), Inches(4.1), Inches(1.1),
                 fill_color=C_CARD, line_color=col, line_width=Pt(1))
        add_textbox(slide, title, Inches(cx+0.12), Inches(by+0.05),
                    Inches(3.8), Inches(0.26),
                    font_size=Pt(9.5), bold=True, color=col)
        add_textbox(slide, formula, Inches(cx+0.12), Inches(by+0.3),
                    Inches(3.85), Inches(0.32),
                    font_size=Pt(9.5), bold=True, color=C_CYAN,
                    font_name='Courier New')
        add_textbox(slide, desc, Inches(cx+0.12), Inches(by+0.62),
                    Inches(3.85), Inches(0.36),
                    font_size=Pt(8.5), color=C_DGRAY)


def build_slide_3_comparison(prs):
    """Slayt 3 — Algoritma Karşılaştırması"""
    slide = add_slide_header(prs,
        "Algoritma Karşılaştırması",
        "VNS vs. Diğer Meta-Sezgisel Yöntemler — Neden VNS Daha Mantıklı?",
        "03"
    )
    
    # Algoritma kartları
    algos = [
        ("VNS", "Variable Neighborhood\nSearch", "⭐ ÖNERİLEN",
         [("✅","Çoklu komşuluk yapısı"),("✅","Lokal optimumdan kaçar"),
          ("✅","Az parametre"),("✅","Proje ağına uyum")],
         C_BLUE, True),
        ("SA", "Simulated\nAnnealing", "",
         [("✅","Lokal optimumdan kaçar"),("⚠️","Sıcaklık parametresi"),
          ("⚠️","Yavaş soğuma"),("❌","Tek komşuluk")],
         C_GRAY, False),
        ("GA", "Genetic\nAlgorithm", "",
         [("✅","Paralel arama"),("⚠️","Popülasyon boyutu"),
          ("⚠️","Crossover ayarı"),("❌","Yüksek maliyet")],
         C_GRAY, False),
        ("ACO", "Ant Colony\nOptimization", "",
         [("✅","Ağlar için iyi"),("⚠️","Feromon karmaşık"),
          ("⚠️","Çok parametre"),("❌","Erken yakınsama")],
         C_GRAY, False),
        ("TS", "Tabu\nSearch", "",
         [("✅","Hafıza mekanizması"),("⚠️","Liste boyutu"),
          ("⚠️","Kısıt tanımı zor"),("❌","Tek komşuluk")],
         C_GRAY, False),
    ]
    
    for idx, (abbr, full, badge, pros, col, highlight) in enumerate(algos):
        cx = 0.25 + idx * 2.57
        card_col = rgb(0x1E,0x3A,0x5F) if highlight else C_CARD
        border_col = C_BLUE if highlight else rgb(0x2D,0x37,0x48)
        
        add_rect(slide, Inches(cx), Inches(1.38), Inches(2.45), Inches(3.3),
                 fill_color=card_col, line_color=border_col, line_width=Pt(1.5 if highlight else 0.5))
        
        if badge:
            add_rect(slide, Inches(cx+0.5), Inches(1.25), Inches(1.5), Inches(0.28),
                     fill_color=C_BLUE, line_color=C_BLUE, line_width=Pt(0))
            add_textbox(slide, badge, Inches(cx+0.5), Inches(1.25), Inches(1.5), Inches(0.28),
                        font_size=Pt(7.5), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        
        add_textbox(slide, abbr, Inches(cx), Inches(1.52), Inches(2.45), Inches(0.5),
                    font_size=Pt(20), bold=True, color=col if highlight else C_LGRAY,
                    align=PP_ALIGN.CENTER, font_name='Courier New')
        add_textbox(slide, full, Inches(cx), Inches(1.98), Inches(2.45), Inches(0.55),
                    font_size=Pt(8), color=C_DGRAY, align=PP_ALIGN.CENTER)
        
        for pi, (emoji, text) in enumerate(pros):
            add_textbox(slide, f"{emoji}  {text}",
                Inches(cx+0.12), Inches(2.6+pi*0.46), Inches(2.2), Inches(0.4),
                font_size=Pt(9), color=C_LGRAY if highlight else C_GRAY
            )
    
    # Radar grafik
    radar_fig = make_algo_radar_fig()
    buf = fig_to_image(radar_fig)
    slide.shapes.add_picture(buf, Inches(0.3), Inches(4.85),
                              Inches(5.2), Inches(2.45))
    
    # VNS Avantajları sağ taraf
    add_card(slide, Inches(5.65), Inches(4.82), Inches(7.45), Inches(2.48),
             title="⚖️  VNS Neden Daha İyi?", title_color=C_BLUE)
    
    advantages = [
        ("1", "Çoklu Komşuluk (N₁→Nₖ)",
         "Dar yapıdan geniş yapıya geçiş, lokal optimumdan sistematik çıkış sağlar."),
        ("2", "Az Parametre — Kolay Ayarlama",
         "Sadece kmax belirlenir. SA/GA'ya kıyasla çok daha basit kurulum."),
        ("3", "Ağ Topolojisine Doğal Uyum",
         "Aktivite süre değişimleri doğrudan komşuluk yapısına dönüştürülür."),
        ("4", "Teorik Yakınsama Garantisi",
         "Sonlu arama uzayında, yeterli kmax ile global optimuma ulaşılır."),
    ]
    
    for i, (num, title, desc) in enumerate(advantages):
        row, col_i = i // 2, i % 2
        bx = 5.75 + col_i * 3.65
        by = 5.35 + row * 0.9
        
        add_rect(slide, Inches(bx), Inches(by), Inches(0.3), Inches(0.28),
                 fill_color=C_BLUE, line_color=C_BLUE, line_width=Pt(0))
        add_textbox(slide, num, Inches(bx), Inches(by), Inches(0.3), Inches(0.28),
                    font_size=Pt(9), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, title, Inches(bx+0.35), Inches(by),
                    Inches(3.15), Inches(0.3),
                    font_size=Pt(9.5), bold=True, color=C_WHITE)
        add_textbox(slide, desc, Inches(bx+0.35), Inches(by+0.3),
                    Inches(3.15), Inches(0.5),
                    font_size=Pt(8.5), color=C_GRAY)


def build_slide_4_problem_class(prs):
    """Slayt 4 — Optimizasyon Problem Sınıfı"""
    slide = add_slide_header(prs,
        "Optimizasyon Problem Sınıfı",
        "Proje Ağı Problemi Hangi Kategoriye Giriyor? Neden Meta-Sezgisel Gerekli?",
        "04"
    )
    
    # Taksonomi
    add_textbox(slide, "Optimizasyon Problemleri",
        Inches(3.5), Inches(1.4), Inches(6.3), Inches(0.42),
        font_size=Pt(13), bold=True, color=C_BLUE, align=PP_ALIGN.CENTER
    )
    add_rect(slide, Inches(3.5), Inches(1.4), Inches(6.3), Inches(0.42),
             fill_color=rgb(0x1E,0x3A,0x5F), line_color=C_BLUE, line_width=Pt(1))
    add_textbox(slide, "Optimizasyon Problemleri",
        Inches(3.5), Inches(1.4), Inches(6.3), Inches(0.42),
        font_size=Pt(12.5), bold=True, color=C_BLUE, align=PP_ALIGN.CENTER)
    
    # Seviye 2
    l2 = [("Sürekli Opt.", C_DGRAY, False),
          ("Kombinatoryal Opt. ✓", C_PURPLE, True),
          ("Stokastik Opt.", C_DGRAY, False)]
    for i, (lbl, col, active) in enumerate(l2):
        bx = 1.0 + i * 4.0
        add_rect(slide, Inches(bx), Inches(2.05), Inches(3.5), Inches(0.38),
                 fill_color=rgb(0x2E,0x1A,0x5F) if active else C_ACCENT,
                 line_color=col, line_width=Pt(1))
        add_textbox(slide, lbl, Inches(bx), Inches(2.05), Inches(3.5), Inches(0.38),
                    font_size=Pt(10.5), bold=active, color=col, align=PP_ALIGN.CENTER)
    
    # Seviye 3
    l3 = [("Ağ Optimizasyonu ✓", C_BLUE, True),
          ("TSP", C_DGRAY, False),
          ("Çizelgeleme", C_DGRAY, False)]
    for i, (lbl, col, active) in enumerate(l3):
        bx = 1.0 + i * 4.0
        add_rect(slide, Inches(bx), Inches(2.62), Inches(3.5), Inches(0.38),
                 fill_color=rgb(0x1E,0x3A,0x5F) if active else C_ACCENT,
                 line_color=col, line_width=Pt(1))
        add_textbox(slide, lbl, Inches(bx), Inches(2.62), Inches(3.5), Inches(0.38),
                    font_size=Pt(10.5), bold=active, color=col, align=PP_ALIGN.CENTER)
    
    # Seviye 4
    add_rect(slide, Inches(2.5), Inches(3.18), Inches(8.3), Inches(0.42),
             fill_color=rgb(0x06,0x3B,0x2A), line_color=C_GREEN, line_width=Pt(1.5))
    add_textbox(slide, "✓  Proje Ağı / CPM-PERT Optimizasyonu",
        Inches(2.5), Inches(3.18), Inches(8.3), Inches(0.42),
        font_size=Pt(12), bold=True, color=C_GREEN, align=PP_ALIGN.CENTER)
    
    # 3 Sınıf Kartları
    class_cards = [
        ("📈", "Basit Versiyon", "Kaynak kısıtı yok.\nSadece ET/LT hesabı.\nDijkstra ile polinom zamanda çözülür.",
         "Sınıf: P", C_GREEN, rgb(0x06,0x3B,0x2A)),
        ("💰", "Crashing Versiyonu", "Süre-maliyet dengesi.\nDoğrusal Program (LP) olarak formüle edilir.\nKüçük ağlarda tam çözüm mümkün.",
         "Sınıf: LP / P", C_BLUE, rgb(0x1E,0x3A,0x5F)),
        ("🧩", "Kaynak Kısıtlı (RCPSP)", "Kaynak kısıtlamaları eklenir.\nNP-Hard kategorisine girer.\nMeta-sezgiseller zorunlu hale gelir.",
         "Sınıf: NP-Hard", C_RED, rgb(0x3D,0x0A,0x0A)),
    ]
    
    for idx, (icon, title, desc, badge, col, bg) in enumerate(class_cards):
        cx = 0.25 + idx * 4.38
        add_rect(slide, Inches(cx), Inches(3.8), Inches(4.1), Inches(1.85),
                 fill_color=bg, line_color=col, line_width=Pt(1))
        add_textbox(slide, icon, Inches(cx+0.12), Inches(3.85),
                    Inches(0.55), Inches(0.5), font_size=Pt(22))
        add_textbox(slide, title, Inches(cx+0.7), Inches(3.88),
                    Inches(3.2), Inches(0.35), font_size=Pt(11.5), bold=True, color=C_WHITE)
        add_textbox(slide, desc, Inches(cx+0.12), Inches(4.28),
                    Inches(3.9), Inches(0.85), font_size=Pt(9.5), color=C_GRAY)
        add_rect(slide, Inches(cx+0.12), Inches(5.45), Inches(1.8), Inches(0.28),
                 fill_color=col, line_color=col, line_width=Pt(0))
        add_textbox(slide, badge, Inches(cx+0.12), Inches(5.45), Inches(1.8), Inches(0.28),
                    font_size=Pt(9), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    
    # Yöntem seçim tablosu
    add_textbox(slide, "📋  Yöntem Seçim Kılavuzu",
        Inches(0.25), Inches(5.88), Inches(8.0), Inches(0.3),
        font_size=Pt(11), bold=True, color=C_BLUE)
    
    table_rows = [
        ["Yöntem", "Uygulama Alanı", "Ölçek", "Karmaşıklık"],
        ["Dijkstra / CPM", "Kritik yol bulma", "Her ölçek", "O(n log n)"],
        ["LP / Simplex", "Crashing problemi", "≤ 100 aktivite", "Polinom"],
        ["VNS ⭐", "Tüm versiyonlar", "Her ölçek", "O(kmax·n·LS)"],
        ["GA / SA", "RCPSP", "Orta-büyük", "O(G·P·n)"],
    ]
    
    col_ws = [2.4, 3.0, 2.0, 2.2]
    for ri, row in enumerate(table_rows):
        cx2 = 0.25
        for ci, (cell, cw) in enumerate(zip(row, col_ws)):
            is_h   = ri == 0
            is_vns = 'VNS' in row[0] and not is_h
            bg2 = rgb(0x1E,0x3A,0x5F) if is_h else (rgb(0x1E,0x2A,0x4F) if is_vns else C_ACCENT)
            fc2 = C_BLUE if is_h else (C_ORANGE if is_vns else C_GRAY)
            add_rect(slide, Inches(cx2), Inches(6.18+ri*0.25), Inches(cw), Inches(0.24),
                     fill_color=bg2, line_color=rgb(0x2D,0x37,0x48), line_width=Pt(0.3))
            add_textbox(slide, cell,
                Inches(cx2+0.06), Inches(6.18+ri*0.25), Inches(cw-0.1), Inches(0.24),
                font_size=Pt(8.5), bold=is_h or is_vns, color=fc2)
            cx2 += cw
    
    # Karmaşıklık haritası
    cmap_fig = make_complexity_map_fig()
    buf = fig_to_image(cmap_fig)
    slide.shapes.add_picture(buf, Inches(9.7), Inches(3.78),
                              Inches(3.4), Inches(3.5))


def build_slide_5_vns_detail(prs):
    """Slayt 5 — VNS Detaylı İnceleme"""
    slide = add_slide_header(prs,
        "VNS Algoritması — Detaylı İnceleme",
        "Variable Neighborhood Search: Teorik Temel, Yapı ve Matematiksel Çerçeve",
        "05"
    )
    
    # Akış diyagramı figürü
    flow_fig = make_vns_flowchart_fig()
    buf = fig_to_image(flow_fig)
    slide.shapes.add_picture(buf, Inches(0.25), Inches(1.38),
                              Inches(4.2), Inches(5.9))
    
    # Pseudocode kartı
    add_card(slide, Inches(4.6), Inches(1.38), Inches(4.6), Inches(5.9),
             title="  Sözde Kod (Pseudocode)", title_color=C_BLUE)
    
    pseudocode_lines = [
        ("procedure VNS(s₀, kmax, maxIter):", C_BLUE),
        ("  s ← s₀                // başlangıç", C_LGRAY),
        ("  iter ← 0", C_LGRAY),
        ("", ''),
        ("  while iter < maxIter do", C_ORANGE),
        ("    k ← 1", C_LGRAY),
        ("    while k ≤ kmax do", C_ORANGE),
        ("      // SHAKE", C_DGRAY),
        ("      s' ← Shake(s, Nₖ)", C_CYAN),
        ("      // LOCAL SEARCH", C_DGRAY),
        ("      s'' ← LocalSearch(s', N₁)", C_CYAN),
        ("      // MOVE OR NOT", C_DGRAY),
        ("      if f(s'') < f(s) then", C_GREEN),
        ("        s ← s''", C_GREEN),
        ("        k ← 1   // sıfırla!", C_GREEN),
        ("      else", rgb(0xFC,0xA5,0xA5)),
        ("        k ← k+1 // genişlet", rgb(0xFC,0xA5,0xA5)),
        ("      end if", C_GRAY),
        ("    end while", C_ORANGE),
        ("    iter ← iter + 1", C_LGRAY),
        ("  end while", C_ORANGE),
        ("  return s", C_BLUE),
        ("end procedure", C_BLUE),
    ]
    
    for i, (line, col) in enumerate(pseudocode_lines):
        if col:
            add_textbox(slide, line,
                Inches(4.72), Inches(1.88 + i * 0.175),
                Inches(4.35), Inches(0.19),
                font_size=Pt(8), color=col, font_name='Courier New'
            )
    
    # Komşuluk yapıları
    nbh_fig = make_neighborhood_fig()
    buf = fig_to_image(nbh_fig)
    slide.shapes.add_picture(buf, Inches(9.3), Inches(1.38),
                              Inches(3.9), Inches(2.6))
    
    # Teorik özellikler
    add_card(slide, Inches(9.3), Inches(4.1), Inches(3.9), Inches(3.18),
             title="📐  Teorik Özellikler", title_color=C_ORANGE)
    
    theory_items = [
        ("Tamlık", "Yeterli kmax ile global\noptimum bulunabilir"),
        ("Yakınsama", "Sonlu uzayda sonlu\nadımda durur"),
        ("Karmaşıklık", "O(kmax×|Nₖ|×LS)"),
        ("Varyantlar", "RVNS, BVNS, GVNS,\nVNDS"),
    ]
    
    for i, (t, d) in enumerate(theory_items):
        by = Inches(4.6 + i * 0.67)
        add_rect(slide, Inches(9.4), by, Inches(3.7), Inches(0.6),
                 fill_color=C_ACCENT, line_color=rgb(0x2D,0x37,0x48), line_width=Pt(0.4))
        add_textbox(slide, t, Inches(9.48), by+Inches(0.04),
                    Inches(1.2), Inches(0.26),
                    font_size=Pt(9.5), bold=True, color=C_ORANGE)
        add_textbox(slide, d, Inches(10.72), by+Inches(0.04),
                    Inches(2.3), Inches(0.5),
                    font_size=Pt(8.5), color=C_GRAY)


def build_slide_6_example(prs):
    """Slayt 6 — Örnek Problem Çözümü"""
    slide = add_slide_header(prs,
        "Örnek Problem Çözümü",
        "Widgetco Üretim Projesi — Adım Adım VNS ile Crashing Optimizasyonu",
        "06"
    )
    
    # Problem kutusu
    add_rect(slide, Inches(0.3), Inches(1.4), Inches(12.73), Inches(0.72),
             fill_color=rgb(0x1E,0x26,0x40), line_color=C_ORANGE, line_width=Pt(1))
    add_textbox(slide,
        "🏭  Problem: Widgetco şirketi rakip ürününün 26 gün içinde piyasaya çıkacağını öğreniyor. "
        "Normal proje süresi 38 gündür. Her aktiviteye ek kaynak tahsis ederek süre kısaltılabilir (crashing). "
        "Hedef: Projeyi 25 günde tamamlamak için minimum toplam crash maliyetini bul.",
        Inches(0.42), Inches(1.43), Inches(12.5), Inches(0.66),
        font_size=Pt(10), color=rgb(0xFD,0xE6,0x8A)
    )
    
    # Adım 1: Aktivite tablosu
    add_textbox(slide, "📋  Adım 1: Proje Verisi",
        Inches(0.3), Inches(2.28), Inches(5.5), Inches(0.3),
        font_size=Pt(11), bold=True, color=C_BLUE)
    
    table_data = [
        ["Akt.", "Önceki", "Süre", "Max\nCrash", "Maliyet/gün"],
        ["A (1→2)", "—",   "6g",  "2g", "$300"],
        ["B (1→3)", "—",   "9g",  "3g", "$150"],
        ["C (2→3)", "A",   "8g",  "2g", "$200"],
        ["D (2→4)", "A",   "7g",  "2g", "$250"],
        ["E (3→5)", "B,C", "5g",  "1g", "$400"],
        ["F (4→5)", "D",   "12g", "4g", "$100 ★"],
    ]
    
    col_ws2 = [1.1, 0.8, 0.65, 0.8, 1.0]
    for ri, row in enumerate(table_data):
        cx2 = 0.3
        for ci, (cell, cw) in enumerate(zip(row, col_ws2)):
            is_h   = ri == 0
            is_f   = 'F' in row[0] and not is_h
            bg2 = rgb(0x1E,0x3A,0x5F) if is_h else (rgb(0x06,0x3B,0x2A) if is_f else C_ACCENT)
            fc2 = C_BLUE if is_h else (C_GREEN if is_f else C_GRAY)
            add_rect(slide, Inches(cx2), Inches(2.58+ri*0.27), Inches(cw), Inches(0.25),
                     fill_color=bg2, line_color=rgb(0x2D,0x37,0x48), line_width=Pt(0.3))
            add_textbox(slide, cell,
                Inches(cx2+0.04), Inches(2.58+ri*0.27), Inches(cw-0.08), Inches(0.25),
                font_size=Pt(8.5), bold=is_h or is_f, color=fc2)
            cx2 += cw
    
    # Adım 2: ET/LT hesabı figürü
    add_textbox(slide, "⏱️  Adım 2-3: ET / LT / Total Float",
        Inches(0.3), Inches(4.57), Inches(8.0), Inches(0.3),
        font_size=Pt(11), bold=True, color=C_PURPLE)
    
    et_lt_fig = make_et_lt_table_fig()
    buf = fig_to_image(et_lt_fig)
    slide.shapes.add_picture(buf, Inches(0.3), Inches(4.88),
                              Inches(8.3), Inches(2.48))
    
    # Kritik yol
    add_textbox(slide, "🔴  Kritik Yol: 1 → 2 → 4 → 5",
        Inches(4.7), Inches(2.28), Inches(5.4), Inches(0.3),
        font_size=Pt(11), bold=True, color=C_RED)
    
    # Ağ figürü
    net_fig = make_widgetco_network_fig(title="Widgetco — Proje Ağı")
    buf = fig_to_image(net_fig)
    slide.shapes.add_picture(buf, Inches(4.65), Inches(2.6),
                              Inches(5.3), Inches(2.0))
    
    # VNS iterasyon tablosu
    add_textbox(slide, "🔍  Adım 4: VNS İterasyonları",
        Inches(8.75), Inches(4.57), Inches(4.3), Inches(0.3),
        font_size=Pt(11), bold=True, color=C_GREEN)
    
    iter_rows = [
        ["İter", "k", "f(s)", "Kabul?"],
        ["1", "1", "$450→$300", "✓"],
        ["2", "1", "$300→$100", "✓"],
        ["3", "1", "$100", "✗ k←2"],
        ["4", "2", "$100", "✗ k←3,4"],
        ["5+", "4", "$100", "✓ DUR"],
    ]
    
    col_ws3 = [0.55, 0.45, 1.45, 1.2]
    for ri, row in enumerate(iter_rows):
        cx3 = 8.8
        for ci, (cell, cw) in enumerate(zip(row, col_ws3)):
            is_h  = ri == 0
            is_ok = '✓' == row[-1] and not is_h
            is_dur = 'DUR' in row[-1]
            bg3 = rgb(0x1E,0x3A,0x5F) if is_h else (
                  rgb(0x06,0x3B,0x2A) if is_dur else (
                  rgb(0x06,0x3B,0x2A) if is_ok else C_ACCENT))
            fc3 = C_BLUE if is_h else (C_GREEN if is_ok or is_dur else C_GRAY)
            add_rect(slide, Inches(cx3), Inches(4.87+ri*0.26), Inches(cw), Inches(0.24),
                     fill_color=bg3, line_color=rgb(0x2D,0x37,0x48), line_width=Pt(0.3))
            add_textbox(slide, cell,
                Inches(cx3+0.04), Inches(4.87+ri*0.26), Inches(cw-0.08), Inches(0.24),
                font_size=Pt(8.5), bold=is_h or is_dur, color=fc3)
            cx3 += cw
    
    # Sonuç kutuları
    result_data = [("38", "Orijinal\nSüre", C_GRAY), ("→", "", C_DGRAY),
                   ("25", "Hedef\nSüre", C_GREEN), ("=", "", C_DGRAY),
                   ("$100", "Min.\nMaliyet", C_BLUE)]
    
    rsx = 8.8
    for val, lbl, col in result_data:
        if val in ('→', '='):
            add_textbox(slide, val, Inches(rsx), Inches(6.75),
                        Inches(0.35), Inches(0.55),
                        font_size=Pt(20), color=C_DGRAY, align=PP_ALIGN.CENTER)
            rsx += 0.35
        else:
            add_rect(slide, Inches(rsx), Inches(6.68), Inches(1.3), Inches(0.72),
                     fill_color=C_CARD, line_color=col, line_width=Pt(1.2))
            add_textbox(slide, val, Inches(rsx), Inches(6.7), Inches(1.3), Inches(0.42),
                        font_size=Pt(18), bold=True, color=col, align=PP_ALIGN.CENTER)
            add_textbox(slide, lbl, Inches(rsx), Inches(7.1), Inches(1.3), Inches(0.28),
                        font_size=Pt(7.5), color=C_DGRAY, align=PP_ALIGN.CENTER)
            rsx += 1.35


def build_slide_7_python(prs):
    """Slayt 7 — Python Kodu ve Çıktılar"""
    slide = add_slide_header(prs,
        "Python ile VNS Uygulaması",
        "Tam Çalışan Kod, Terminal Çıktıları ve Görselleştirme",
        "07"
    )
    
    # Kod bloğu (sol)
    add_rect(slide, Inches(0.3), Inches(1.38), Inches(6.5), Inches(6.1),
             fill_color=rgb(0x0D,0x11,0x17), line_color=rgb(0x30,0x36,0x3D), line_width=Pt(1))
    
    # Başlık bar
    add_rect(slide, Inches(0.3), Inches(1.38), Inches(6.5), Inches(0.36),
             fill_color=rgb(0x21,0x26,0x2D), line_color=rgb(0x30,0x36,0x3D), line_width=Pt(0))
    add_textbox(slide, "🐍  vns_project_network.py",
        Inches(0.5), Inches(1.38), Inches(6.0), Inches(0.36),
        font_size=Pt(9), color=rgb(0x8B,0x94,0x9E), font_name='Courier New')
    
    code_lines = [
        ("import random, copy, networkx as nx", C_LGRAY),
        ("import matplotlib.pyplot as plt", C_LGRAY),
        ("import numpy as np", C_LGRAY),
        ("", ''),
        ("# Widgetco Proje Ağı", rgb(0x62,0x72,0xA4)),
        ("activities = {", C_LGRAY),
        ("  (1,2): {'duration':6,'max_crash':2,'cost':300},", C_GRAY),
        ("  (4,5): {'duration':12,'max_crash':4,'cost':100},", C_ORANGE),
        ("  ...}", C_LGRAY),
        ("", ''),
        ("def vns(acts, kmax=4, max_iter=100):", rgb(0x50,0xFA,0x7B)),
        ("  s = greedy_initial(acts)  # başlangıç", C_GRAY),
        ("  for iter in range(max_iter):", C_ORANGE),
        ("    k = 1", C_LGRAY),
        ("    while k <= kmax:", C_ORANGE),
        ("      s'  = Shake(s, Nₖ)    # perturb", rgb(0x8B,0x5C,0xF6)),
        ("      s'' = LocalSearch(s')  # improve", rgb(0x8B,0x5C,0xF6)),
        ("      if f(s'') < f(s):", rgb(0x10,0xB9,0x81)),
        ("        s = s''; k = 1      # accept", rgb(0x10,0xB9,0x81)),
        ("      else:", rgb(0xFC,0xA5,0xA5)),
        ("        k += 1              # expand", rgb(0xFC,0xA5,0xA5)),
        ("  return s", C_BLUE),
        ("", ''),
        ("best, history = vns(activities)", rgb(0x50,0xFA,0x7B)),
        ("print(f'Maliyet: ${total_cost(acts,best)}')", C_LGRAY),
    ]
    
    for i, (line, col) in enumerate(code_lines):
        if col:
            add_textbox(slide, line,
                Inches(0.4), Inches(1.8 + i * 0.205),
                Inches(6.25), Inches(0.21),
                font_size=Pt(7.8), color=col, font_name='Courier New'
            )
    
    # Python çıktı figürü (sağ)
    py_fig = make_python_output_fig()
    buf = fig_to_image(py_fig)
    slide.shapes.add_picture(buf, Inches(6.95), Inches(1.38),
                              Inches(6.1), Inches(3.1))
    
    # Karşılaştırma grafiği
    conv_fig = make_convergence_fig()
    buf = fig_to_image(conv_fig)
    slide.shapes.add_picture(buf, Inches(6.95), Inches(4.6),
                              Inches(6.1), Inches(2.78))
    
    # Kurulum talimatı
    add_rect(slide, Inches(0.3), Inches(7.1), Inches(6.5), Inches(0.32),
             fill_color=rgb(0x06,0x3B,0x2A), line_color=C_GREEN, line_width=Pt(0.8))
    add_textbox(slide,
        "pip3 install networkx matplotlib numpy python-pptx  →  python3 vns_project_network.py",
        Inches(0.4), Inches(7.1), Inches(6.35), Inches(0.32),
        font_size=Pt(8), color=C_GREEN, font_name='Courier New'
    )


def build_slide_8_summary(prs):
    """Slayt 8 — Özet & Sonuç"""
    slide = add_slide_header(prs,
        "Özet & Sonuç",
        "Proje Ağı Optimizasyonunda VNS Yaklaşımının Değerlendirmesi",
        "08"
    )
    
    # Ana mesajlar
    messages = [
        ("🔗", "Proje Ağı (CPM/PERT)",
         "Faaliyetler ve bağımlılıklar yönlü bir grafik ile modellenir.\n"
         "ET/LT/TF hesapları ile kritik yol belirlenir. TF=0 olan tüm aktiviteler kritik aktivitedir.",
         C_BLUE),
        ("📐", "Matematiksel Formülasyon",
         "min Σ cᵢⱼ·dᵢⱼ  s.t.  xⱼ≥xᵢ+tᵢⱼ−dᵢⱼ, xₙ≤T, 0≤dᵢⱼ≤Δᵢⱼ\n"
         "Küçük ağlarda LP/Simplex ile tam çözüm, büyük ağlarda VNS ile sezgisel çözüm.",
         C_PURPLE),
        ("🔍", "VNS Algoritması",
         "Shake → LocalSearch → Move or Not döngüsü ile çoklu komşuluk yapısında arama.\n"
         "k=1'den kmax'a genişleme, lokal optimumdan sistematik çıkışı sağlar.",
         C_GREEN),
        ("🏭", "Widgetco Örneği",
         "F aktivitesi 1 gün kısaltıldı → Proje 38→25 gün → Min. maliyet = $100.\n"
         "VNS, LP ile aynı optimal sonucu buldu; büyük ağlarda ise LP'den çok daha hızlı.",
         C_ORANGE),
    ]
    
    for idx, (icon, title, desc, col) in enumerate(messages):
        row, c = idx // 2, idx % 2
        bx = 0.3 + c * 6.55
        by = 1.4 + row * 2.15
        
        add_rect(slide, Inches(bx), Inches(by), Inches(6.3), Inches(1.9),
                 fill_color=C_CARD, line_color=col, line_width=Pt(1.2))
        add_textbox(slide, icon, Inches(bx+0.15), Inches(by+0.08),
                    Inches(0.6), Inches(0.55), font_size=Pt(24))
        add_textbox(slide, title, Inches(bx+0.78), Inches(by+0.1),
                    Inches(5.35), Inches(0.35),
                    font_size=Pt(12), bold=True, color=C_WHITE)
        add_textbox(slide, desc, Inches(bx+0.18), Inches(by+0.52),
                    Inches(5.95), Inches(1.2),
                    font_size=Pt(9.5), color=C_GRAY)
    
    # Sonuç kutusu
    add_rect(slide, Inches(0.3), Inches(5.85), Inches(12.73), Inches(1.05),
             fill_color=rgb(0x1E,0x3A,0x5F), line_color=C_BLUE, line_width=Pt(1.5))
    add_textbox(slide, "🎯  Sonuç",
        Inches(0.45), Inches(5.88), Inches(2.0), Inches(0.3),
        font_size=Pt(11), bold=True, color=C_BLUE)
    add_textbox(slide,
        "VNS, proje ağı optimizasyonunda az parametre ile çoklu komşuluk sayesinde lokal optimumdan kaçabilmesi, "
        "hem LP hem de RCPSP gibi NP-Hard problemlere uygulanabilmesi ve pratik proje ağlarında kanıtlanmış "
        "performansı ile öne çıkan güçlü bir meta-sezgisel yöntemdir.",
        Inches(0.45), Inches(6.2), Inches(12.35), Inches(0.65),
        font_size=Pt(10.5), color=C_LGRAY
    )
    
    # Alt referans
    add_textbox(slide,
        "Kaynak: Operations Research — Network Models, Section 8.4 CPM & PERT  |  "
        "VNS: Mladenović & Hansen (1997)",
        Inches(0.3), Inches(7.1), Inches(12.73), Inches(0.28),
        font_size=Pt(8), color=C_DGRAY, align=PP_ALIGN.CENTER
    )


# ═══════════════════════════════════════════════════════════
# ANA FONKSİYON
# ═══════════════════════════════════════════════════════════

def main():
    print("PowerPoint oluşturuluyor...")
    
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H
    
    steps = [
        ("Kapak slaytı",         build_slide_0_cover),
        ("Proje Ağı Nedir?",     build_slide_1_intro),
        ("Formülasyon",          build_slide_2_formulation),
        ("Karşılaştırma",        build_slide_3_comparison),
        ("Problem Sınıfı",       build_slide_4_problem_class),
        ("VNS Detay",            build_slide_5_vns_detail),
        ("Örnek Çözüm",          build_slide_6_example),
        ("Python Kodu",          build_slide_7_python),
        ("Özet & Sonuç",         build_slide_8_summary),
    ]
    
    for i, (name, fn) in enumerate(steps):
        print(f"  [{i+1}/{len(steps)}] {name}...", end='', flush=True)
        fn(prs)
        print(" ✓")
    
    out_path = "VNS_Proje_Agi_Sunumu.pptx"
    prs.save(out_path)
    print(f"\n✅ PowerPoint kaydedildi: {out_path}")
    print(f"   Slayt sayısı: {len(prs.slides)}")

if __name__ == '__main__':
    main()
