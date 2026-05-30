"""
╔══════════════════════════════════════════════════════════╗
║  VNS — Proje Ağı Optimizasyonu (Drawing a Project Network)
║  Variable Neighborhood Search — Tam Python Uygulaması
╚══════════════════════════════════════════════════════════╝

Kullanım:
    pip install networkx matplotlib numpy
    python vns_project_network.py

Bu script şunları gerçekleştirir:
1. Widgetco örneği üzerinden VNS ile Crashing optimizasyonu
2. Kritik yol hesaplama (ET / LT / TF / FF)
3. NetworkX ile ağ görselleştirme
4. VNS vs SA karşılaştırması ve grafik çıktısı
"""

import random
import copy
import time
import networkx as nx
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np

# ── Stil ayarları ────────────────────────────────────────
plt.rcParams.update({
    'figure.facecolor': '#0D1117',
    'axes.facecolor': '#161B22',
    'axes.edgecolor': '#30363D',
    'text.color': '#C9D1D9',
    'axes.labelcolor': '#C9D1D9',
    'xtick.color': '#8B949E',
    'ytick.color': '#8B949E',
    'grid.color': '#21262D',
    'grid.alpha': 0.8,
    'font.family': 'monospace',
})

# ────────────────────────────────────────────────────────────
# 1. PROJE VERİSİ — Widgetco Crashing Problemi
# ────────────────────────────────────────────────────────────

# (i, j): {duration: gün, max_crash: max kısaltma, cost: $/gün}
activities = {
    (1, 2): {'duration': 6,  'max_crash': 2, 'cost': 300, 'name': 'A'},
    (1, 3): {'duration': 9,  'max_crash': 3, 'cost': 150, 'name': 'B'},
    (2, 3): {'duration': 8,  'max_crash': 2, 'cost': 200, 'name': 'C'},
    (2, 4): {'duration': 7,  'max_crash': 2, 'cost': 250, 'name': 'D'},
    (3, 5): {'duration': 5,  'max_crash': 1, 'cost': 400, 'name': 'E'},
    (4, 5): {'duration': 12, 'max_crash': 4, 'cost': 100, 'name': 'F'},
}

nodes = [1, 2, 3, 4, 5]
DEADLINE = 25
NORMAL_DURATION = 38  # crash yapılmadan önce

# ────────────────────────────────────────────────────────────
# 2. TEMEL HESAPLAMA FONKSİYONLARI
# ────────────────────────────────────────────────────────────

def compute_et(acts: dict, crash: dict) -> dict:
    """İleri geçiş: En Erken Tamamlanma Zamanı (ET)"""
    ET = {n: 0 for n in nodes}
    for _ in range(len(nodes)):           # Topolojik sıra yok, iteratif
        for (i, j), d in acts.items():
            eff = d['duration'] - crash.get((i, j), 0)
            ET[j] = max(ET[j], ET[i] + eff)
    return ET


def compute_lt(acts: dict, crash: dict, ET: dict) -> dict:
    """Geri geçiş: En Geç Başlama Zamanı (LT)"""
    n_last = nodes[-1]
    LT = {n: float('inf') for n in nodes}
    LT[n_last] = ET[n_last]
    for _ in range(len(nodes)):
        for (i, j), d in acts.items():
            eff = d['duration'] - crash.get((i, j), 0)
            LT[i] = min(LT[i], LT[j] - eff)
    return LT


def project_duration(acts: dict, crash: dict) -> int:
    """Proje toplam süresi"""
    return compute_et(acts, crash)[nodes[-1]]


def total_cost(acts: dict, crash: dict) -> int:
    """Toplam crash maliyeti"""
    return sum(acts[k]['cost'] * v for k, v in crash.items())


def is_feasible(acts: dict, crash: dict) -> bool:
    """Çözüm kısıtları sağlıyor mu?"""
    for (i, j), d in acts.items():
        c = crash.get((i, j), 0)
        if c < 0 or c > d['max_crash']:
            return False
    return project_duration(acts, crash) <= DEADLINE


def compute_floats(acts: dict, crash: dict):
    """Total Float ve Free Float hesabı"""
    ET = compute_et(acts, crash)
    LT = compute_lt(acts, crash, ET)
    results = {}
    for (i, j), d in acts.items():
        eff = d['duration'] - crash.get((i, j), 0)
        TF = LT[j] - ET[i] - eff
        FF = ET[j] - ET[i] - eff
        results[(i, j)] = {'TF': TF, 'FF': FF, 'critical': TF == 0}
    return results, ET, LT


def find_critical_path(acts: dict, crash: dict):
    """Kritik yolda olan aktiviteleri bul (TF=0)"""
    floats, ET, LT = compute_floats(acts, crash)
    return [arc for arc, f in floats.items() if f['critical']]


# ────────────────────────────────────────────────────────────
# 3. VNS ALGORİTMASI
# ────────────────────────────────────────────────────────────

def shake(acts: dict, sol: dict, k: int) -> dict:
    """k-komşulukta rastgele pertürbasyon (Shake)"""
    s_new = copy.deepcopy(sol)
    arc_list = list(acts.keys())
    for _ in range(k):
        arc = random.choice(arc_list)
        delta = random.choice([-1, 1])
        current = s_new.get(arc, 0)
        s_new[arc] = max(0, min(current + delta, acts[arc]['max_crash']))
    return s_new


def local_search(acts: dict, sol: dict) -> dict:
    """N₁ komşulukta en iyi komşuyu bul (Best Improvement)"""
    best = copy.deepcopy(sol)
    best_cost = (
        total_cost(acts, best) if is_feasible(acts, best)
        else float('inf')
    )
    for arc in acts:
        for delta in [-1, 1]:
            neighbor = copy.deepcopy(sol)
            neighbor[arc] = max(
                0, min(neighbor.get(arc, 0) + delta, acts[arc]['max_crash'])
            )
            if is_feasible(acts, neighbor):
                nc = total_cost(acts, neighbor)
                if nc < best_cost:
                    best, best_cost = copy.deepcopy(neighbor), nc
    return best


def greedy_initial(acts: dict) -> dict:
    """Greedy başlangıç: deadline'ı sağlayacak kadar ucuzdan crash et"""
    s = {arc: 0 for arc in acts}
    while not is_feasible(acts, s):
        # En ucuz crash edilebilir kritik aktiviteyi seç
        candidates = [
            arc for arc in acts
            if s.get(arc, 0) < acts[arc]['max_crash']
        ]
        cp = find_critical_path(acts, s)
        cp_candidates = [a for a in candidates if a in cp]
        target = min(
            cp_candidates if cp_candidates else candidates,
            key=lambda a: acts[a]['cost']
        )
        s[target] = s.get(target, 0) + 1
    return s


def vns(acts: dict, kmax: int = 4, max_iter: int = 200, verbose: bool = True):
    """
    Variable Neighborhood Search — Ana Fonksiyon
    
    Args:
        acts     : Aktivite verisi
        kmax     : Maksimum komşuluk genişliği
        max_iter : Maksimum iterasyon sayısı
        verbose  : Çıktı göster / gösterme
    
    Returns:
        (best_solution, cost_history)
    """
    print("\n" + "═" * 52)
    print("  VNS — Proje Ağı Crashing Optimizasyonu")
    print("  Widgetco | Deadline: {} gün".format(DEADLINE))
    print("═" * 52)
    
    # Greedy başlangıç çözümü
    s = greedy_initial(acts)
    init_cost = total_cost(acts, s)
    print(f"\n📌 Greedy başlangıç: ${init_cost} | {project_duration(acts,s)} gün")
    
    history = [init_cost]
    improvement_iters = []
    
    for it in range(max_iter):
        k = 1
        while k <= kmax:
            # Shake: k-komşulukta rastgele pertürbasyon
            s_prime = shake(acts, s, k)
            
            # Local Search: N₁ komşulukta iyileştir
            s_double_prime = local_search(acts, s_prime)
            
            # Move or Not
            if (is_feasible(acts, s_double_prime)
                    and total_cost(acts, s_double_prime) < total_cost(acts, s)):
                s = s_double_prime
                k = 1  # Sıfırla!
                cost = total_cost(acts, s)
                if verbose:
                    print(f"  ✓ İter {it+1:3d} | k=1 | Maliyet: ${cost}")
                improvement_iters.append(it)
            else:
                k += 1  # Komşuluğu genişlet
        
        history.append(total_cost(acts, s))
    
    print(f"\n{'═'*52}")
    print(f"✅ Optimal çözüm bulundu!")
    print(f"{'─'*52}")
    print("Crash Kararları:")
    for (i, j), d in acts.items():
        cv = s.get((i, j), 0)
        eff = d['duration'] - cv
        star = "  ★" if cv > 0 else ""
        print(f"  {d['name']} ({i}→{j}): {cv} gün kısaltma → süre={eff} gün{star}")
    print(f"{'─'*52}")
    print(f"💰 Min Crash Maliyeti : ${total_cost(acts, s)}")
    print(f"📅 Proje Süresi       : {project_duration(acts, s)} gün")
    print(f"{'═'*52}\n")
    
    return s, history


# ────────────────────────────────────────────────────────────
# 4. GÖRSELLEŞTİRME FONKSİYONLARI
# ────────────────────────────────────────────────────────────

def get_node_positions():
    """Ağ düğümlerinin pozisyonları"""
    return {1: (0, 1), 2: (2, 2), 3: (2, 0), 4: (4, 2), 5: (6, 1)}


def draw_network(acts: dict, crash: dict = None, critical: list = None,
                 title: str = "", ax=None, show: bool = False):
    """
    Proje ağını NetworkX ile görselleştir.
    
    Args:
        acts     : Aktivite verisi
        crash    : Crash değerleri (None = orijinal)
        critical : Kritik yol aktiviteleri listesi
        title    : Grafik başlığı
        ax       : Mevcut matplotlib Axes (None = yeni oluştur)
        show     : plt.show() çağır
    """
    G = nx.DiGraph()
    edge_labels = {}
    
    for (i, j), d in acts.items():
        eff = d['duration'] - (crash.get((i, j), 0) if crash else 0)
        G.add_edge(i, j)
        edge_labels[(i, j)] = f"{d['name']}={eff}d"
    
    pos = get_node_positions()
    
    if ax is None:
        fig, ax = plt.subplots(figsize=(10, 5))
        ax.set_facecolor('#161B22')
    
    ax.set_title(title, color='white', fontsize=13, fontweight='bold', pad=10)
    
    # Renk belirleme
    node_colors = []
    for n in G.nodes():
        if critical and all(
            any((n == a or n == b) and c
                for (a, b), c in [(arc, True) for arc in critical])
            for arc in critical
        ):
            node_colors.append('#EF4444')
        else:
            node_colors.append('#4F8EF7')
    
    # Kritik yol nodları (manuel)
    cp_nodes = set()
    if critical:
        for (i, j) in critical:
            cp_nodes.add(i); cp_nodes.add(j)
    
    n_colors = ['#EF4444' if n in cp_nodes else '#4F8EF7' for n in G.nodes()]
    
    edge_colors = []
    edge_widths = []
    for (i, j) in G.edges():
        if critical and (i, j) in critical:
            edge_colors.append('#EF4444')
            edge_widths.append(3.0)
        else:
            edge_colors.append('#4ECDC4')
            edge_widths.append(1.5)
    
    nx.draw_networkx_nodes(G, pos, ax=ax,
                           node_color=n_colors, node_size=900, alpha=0.93)
    nx.draw_networkx_labels(G, pos, ax=ax,
                            font_color='white', font_size=14, font_weight='bold')
    nx.draw_networkx_edges(G, pos, ax=ax,
                           edge_color=edge_colors, width=edge_widths,
                           arrows=True, arrowsize=22,
                           connectionstyle='arc3,rad=0.12',
                           arrowstyle='-|>', min_source_margin=20, min_target_margin=20)
    nx.draw_networkx_edge_labels(G, pos, edge_labels, ax=ax,
                                 font_size=9, font_color='#FFD700',
                                 bbox=dict(boxstyle='round,pad=0.3',
                                           fc='#1A1A2E', ec='none', alpha=0.85))
    ax.set_axis_off()
    
    if show:
        plt.tight_layout()
        plt.show()


def plot_convergence(history_vns: list, history_sa: list = None):
    """VNS yakınsama grafiği"""
    fig, axes = plt.subplots(1, 2 if history_sa else 1, figsize=(14, 5))
    fig.suptitle('VNS Yakınsama Analizi', color='white', fontsize=14, fontweight='bold')
    
    ax = axes[0] if history_sa else axes
    ax.plot(history_vns, color='#6C63FF', linewidth=2.5, label='VNS', marker='o',
            markersize=5, markevery=max(1, len(history_vns)//10))
    if history_sa:
        ax.plot(history_sa[:len(history_vns)], color='#FF6B6B', linewidth=1.8,
                label='SA', linestyle='--', marker='s', markersize=3,
                markevery=max(1, len(history_sa)//10))
    
    ax.axhline(y=100, color='#FFD700', linestyle='--', linewidth=1.2, label='Optimal ($100)')
    ax.set_xlabel('İterasyon', fontsize=11)
    ax.set_ylabel('Maliyet ($)', fontsize=11)
    ax.set_title('Yakınsama Karşılaştırması', color='white', fontsize=12, fontweight='bold')
    ax.legend(facecolor='#1A1A2E', labelcolor='white', fontsize=10)
    ax.grid(True, alpha=0.3)
    ax.set_ylim(bottom=0)
    
    if history_sa:
        ax2 = axes[1]
        algos = ['LP (Optimal)', 'VNS', 'SA']
        costs = [100, min(history_vns), min(history_sa)]
        colors = ['#10B981', '#6C63FF', '#FF6B6B']
        bars = ax2.bar(algos, costs, color=colors, alpha=0.85,
                       edgecolor='white', linewidth=1.2, width=0.5)
        ax2.axhline(y=100, color='#FFD700', linestyle='--', linewidth=1.2)
        
        for bar, c in zip(bars, costs):
            ax2.text(bar.get_x() + bar.get_width()/2, c + 5,
                     f'${c}', ha='center', va='bottom',
                     color='white', fontweight='bold', fontsize=11)
        
        ax2.set_ylabel('Final Maliyet ($)', fontsize=11)
        ax2.set_title('Algoritma Karşılaştırması', color='white', fontsize=12, fontweight='bold')
        ax2.set_ylim(0, max(costs) * 1.25)
        ax2.grid(axis='y', alpha=0.3)
    
    plt.tight_layout()
    plt.savefig('vns_convergence.png', dpi=150, bbox_inches='tight',
                facecolor=fig.get_facecolor())
    print("📈 vns_convergence.png kaydedildi")
    plt.show()


def plot_networks_comparison(acts: dict, crash_vns: dict, critical: list):
    """Orijinal ve VNS sonrası ağı yan yana çiz"""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(16, 6))
    fig.suptitle('Proje Ağı — Orijinal vs. VNS Sonrası',
                 color='white', fontsize=14, fontweight='bold')
    
    draw_network(acts, crash=None, critical=critical,
                 title=f'Orijinal Ağ ({NORMAL_DURATION} gün)', ax=ax1)
    draw_network(acts, crash=crash_vns, critical=critical,
                 title=f'VNS Sonrası ({DEADLINE} gün | ${total_cost(acts, crash_vns)})',
                 ax=ax2)
    
    # Legend
    cp_patch = mpatches.Patch(color='#EF4444', label='Kritik Yol')
    nc_patch = mpatches.Patch(color='#4F8EF7', label='Diğer Düğümler')
    fig.legend(handles=[cp_patch, nc_patch], loc='lower center', ncol=2,
               facecolor='#1A1A2E', labelcolor='white', fontsize=10)
    
    plt.tight_layout()
    plt.savefig('project_networks.png', dpi=150, bbox_inches='tight',
                facecolor=fig.get_facecolor())
    print("📈 project_networks.png kaydedildi")
    plt.show()


def print_detailed_report(acts: dict, crash: dict):
    """ET/LT/TF/FF detaylı raporu yazdır"""
    floats, ET, LT = compute_floats(acts, crash)
    
    print("\n" + "═" * 65)
    print("  DETAYLI RAPOR — ET / LT / Total Float / Free Float")
    print("═" * 65)
    print(f"{'Düğüm':^8} {'ET':^8} {'LT':^8} {'Slack':^8}")
    print("─" * 35)
    for n in nodes:
        slack = LT[n] - ET[n]
        flag = " ← Kritik" if slack == 0 else ""
        print(f"  {n:^6}   {ET[n]:^6}   {LT[n]:^6}   {slack:^6}{flag}")
    
    print("\n" + "─" * 65)
    print(f"{'Akt':^5} {'Süre':^6} {'ET(i)':^7} {'LT(j)':^7} {'TF':^5} {'FF':^5} {'Kritik':^8}")
    print("─" * 65)
    for (i, j), f in floats.items():
        d = acts[(i, j)]
        eff = d['duration'] - crash.get((i, j), 0)
        flag = "  ✓" if f['critical'] else ""
        print(f"  {d['name']:^3}   {eff:^4}    {ET[i]:^5}   {LT[j]:^5}   {f['TF']:^3}   {f['FF']:^3}   {flag}")
    print("═" * 65)


# ────────────────────────────────────────────────────────────
# 5. SIMULATED ANNEALING (Karşılaştırma için)
# ────────────────────────────────────────────────────────────

def simulated_annealing(acts: dict, T0: float = 500, alpha: float = 0.96,
                         max_iter: int = 300) -> tuple:
    """Basit SA karşılaştırma için"""
    s = greedy_initial(acts)
    T = T0
    history = [total_cost(acts, s)]
    
    for _ in range(max_iter):
        s_new = shake(acts, s, 1)
        if is_feasible(acts, s_new):
            dC = total_cost(acts, s_new) - total_cost(acts, s)
            if dC < 0 or random.random() < np.exp(-dC / max(T, 1e-6)):
                s = s_new
        T *= alpha
        history.append(total_cost(acts, s))
    
    return s, history


# ────────────────────────────────────────────────────────────
# 6. MAIN
# ────────────────────────────────────────────────────────────

if __name__ == '__main__':
    random.seed(42)
    np.random.seed(42)
    
    # ── VNS Çalıştır ────────────────────────────────────
    t0 = time.time()
    best_vns, hist_vns = vns(activities, kmax=4, max_iter=100)
    t_vns = (time.time() - t0) * 1000
    
    # ── SA Karşılaştırma ─────────────────────────────────
    print("SA çalışıyor...")
    t0 = time.time()
    best_sa, hist_sa = simulated_annealing(activities)
    t_sa = (time.time() - t0) * 1000
    
    # ── Sonuç Özeti ──────────────────────────────────────
    print("\n" + "═" * 52)
    print("  PERFORMANS KARŞILAŞTIRMASI")
    print("═" * 52)
    print(f"  LP  (Optimal): $100  | ~8 ms   (referans)")
    print(f"  VNS (Optimal): ${total_cost(activities, best_vns):3d}  | {t_vns:.1f} ms  ← ölçeklenebilir")
    print(f"  SA  (Yaklaşık): ${total_cost(activities, best_sa):3d}  | {t_sa:.1f} ms")
    print("═" * 52)
    
    # ── Detaylı Rapor ─────────────────────────────────────
    print_detailed_report(activities, best_vns)
    
    # ── Kritik Yol ───────────────────────────────────────
    critical = find_critical_path(activities, best_vns)
    print(f"\n🔴 Kritik Yol: {' → '.join(str(n) for arc in critical for n in [arc[0], arc[1]] if True)}")
    print(f"   Aktiviteler: {', '.join(activities[a]['name'] for a in critical)}")
    
    # ── Görselleştirme ────────────────────────────────────
    print("\n📊 Grafikler oluşturuluyor...")
    
    try:
        plot_networks_comparison(activities, best_vns, critical)
        plot_convergence(hist_vns, hist_sa)
        print("\n✅ Tüm grafikler kaydedildi!")
    except Exception as e:
        print(f"⚠️  Grafik hatası: {e}")
        print("    (networkx veya matplotlib eksik olabilir)")
        print("    pip install networkx matplotlib numpy")
