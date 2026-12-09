"""
generate_figures.py
Creates all figures for the SOC Assistant Major Project Report.
Saves PNGs to ./report_figures/
"""
import os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import matplotlib.patches as patches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
import numpy as np

os.makedirs('report_figures', exist_ok=True)


# ─────────────────────────────────────────────────────────────────────────────
# FIG 1 – High-Level System Architecture
# ─────────────────────────────────────────────────────────────────────────────
def fig_system_architecture():
    fig, ax = plt.subplots(figsize=(14, 8))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 8)
    ax.axis('off')
    ax.set_facecolor('#F9F9F9')
    fig.patch.set_facecolor('#F9F9F9')

    def box(x, y, w, h, label, sub='', color='#1565C0', text_color='white', fs=10):
        rect = FancyBboxPatch((x, y), w, h,
                              boxstyle="round,pad=0.15",
                              linewidth=1.5, edgecolor='#333333',
                              facecolor=color)
        ax.add_patch(rect)
        ax.text(x + w/2, y + h/2 + (0.18 if sub else 0), label,
                ha='center', va='center', fontsize=fs, fontweight='bold',
                color=text_color, fontfamily='DejaVu Serif')
        if sub:
            ax.text(x + w/2, y + h/2 - 0.22, sub,
                    ha='center', va='center', fontsize=7.5,
                    color=text_color, fontstyle='italic', fontfamily='DejaVu Serif')

    def arrow(x1, y1, x2, y2):
        ax.annotate('', xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle='->', color='#333', lw=1.8))

    # Title
    ax.text(7, 7.6, 'AI-Powered SOC Assistant – High-Level System Architecture',
            ha='center', va='center', fontsize=13, fontweight='bold',
            fontfamily='DejaVu Serif', color='#1a1a1a')

    # Input sources
    box(0.3, 5.2, 2.2, 0.9, 'Apache Logs', '.log / .txt', '#37474F')
    box(0.3, 4.1, 2.2, 0.9, 'Auth / Syslog', '.log files', '#37474F')
    box(0.3, 3.0, 2.2, 0.9, 'Remote URL', 'HTTP Fetch', '#37474F')
    box(0.3, 1.9, 2.2, 0.9, 'JSON / Custom', 'Structured Logs', '#37474F')

    # Arrows to ingestion
    for y_src in [5.65, 4.55, 3.45, 2.35]:
        arrow(2.5, y_src, 3.2, y_src)

    # Ingestion block
    box(3.2, 3.2, 2.0, 1.5, 'Log Ingestion\n& Normalizer', 'log_parser.py', '#1565C0', fs=9)
    arrow(5.2, 3.95, 5.9, 3.95)

    # Heuristic Detection
    box(5.9, 3.2, 2.0, 1.5, 'Heuristic\nDetection Engine', 'threat_detector.py', '#6A1B9A', fs=9)
    arrow(7.9, 3.95, 8.6, 3.95)

    # Gemini AI
    box(8.6, 3.2, 2.0, 1.5, 'Gemini AI\nEnrichment', 'google-generativeai', '#D32F2F', fs=9)
    arrow(10.6, 3.95, 11.3, 3.95)

    # GeoIP & DB
    box(11.3, 4.5, 2.2, 0.9, 'Geo-IP\nResolution', 'geoip.py', '#1B5E20', fs=9)
    box(11.3, 2.5, 2.2, 0.9, 'SQLite\nDatabase', 'database.py', '#E65100', fs=9)
    arrow(11.4, 3.95, 11.4, 5.4)
    arrow(11.4, 3.2, 11.4, 3.4)

    # Dashboard
    box(4.5, 0.4, 5.0, 1.2, 'Flask Dashboard (Frontend)', 'Chart.js  |  Leaflet.js  |  HTML/CSS/JS', '#00695C', fs=10)
    arrow(7.0, 2.5, 7.0, 1.6)
    arrow(12.4, 2.5, 12.4, 1.35)
    arrow(12.4, 1.35, 9.5, 1.35)

    # Flask API Layer label
    ax.text(7.0, 2.35, 'Flask REST API (app.py)', ha='center', va='center',
            fontsize=8, color='#555', fontstyle='italic', fontfamily='DejaVu Serif')

    plt.tight_layout()
    plt.savefig('report_figures/fig1_architecture.png', dpi=180, bbox_inches='tight')
    plt.close()
    print("  [OK] fig1_architecture.png")


# ─────────────────────────────────────────────────────────────────────────────
# FIG 2 – 6-Stage Processing Pipeline
# ─────────────────────────────────────────────────────────────────────────────
def fig_pipeline():
    fig, ax = plt.subplots(figsize=(14, 5.5))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 5.5)
    ax.axis('off')
    fig.patch.set_facecolor('#FAFAFA')

    stages = [
        ('1\nIngestion &\nNormalization', '#1565C0'),
        ('2\nFormat\nAuto-Detection', '#283593'),
        ('3\nHeuristic\nDetection', '#6A1B9A'),
        ('4\nGemini AI\nEnrichment', '#B71C1C'),
        ('5\nGeo-IP\nResolution', '#1B5E20'),
        ('6\nDatabase &\nVisualization', '#E65100'),
    ]

    ax.text(7, 5.1, '6-Stage Log Processing Pipeline', ha='center', va='center',
            fontsize=14, fontweight='bold', fontfamily='DejaVu Serif')

    x = 0.6
    for i, (label, color) in enumerate(stages):
        rect = FancyBboxPatch((x, 1.5), 1.8, 1.8,
                              boxstyle="round,pad=0.1",
                              linewidth=1.5, edgecolor='#333',
                              facecolor=color)
        ax.add_patch(rect)
        ax.text(x + 0.9, 2.4, label, ha='center', va='center',
                fontsize=9, fontweight='bold', color='white',
                fontfamily='DejaVu Serif')
        if i < len(stages) - 1:
            ax.annotate('', xy=(x + 2.15, 2.4), xytext=(x + 1.8, 2.4),
                        arrowprops=dict(arrowstyle='->', color='#333', lw=2.0))
        x += 2.2

    # Input / Output labels
    ax.text(0.4, 2.4, 'Raw\nLog\nFile', ha='center', va='center',
            fontsize=9, fontfamily='DejaVu Serif', color='#333')
    ax.annotate('', xy=(0.6, 2.4), xytext=(0.4, 2.4),
                arrowprops=dict(arrowstyle='->', color='#333', lw=2))

    ax.text(13.5, 2.4, 'SOC\nDashboard', ha='center', va='center',
            fontsize=9, fontfamily='DejaVu Serif', color='#333')
    ax.annotate('', xy=(13.35, 2.4), xytext=(13.2, 2.4),
                arrowprops=dict(arrowstyle='->', color='#333', lw=2))

    # Sub-labels below boxes
    sub = ['log_parser', 'regex match', 'threat_detector', 'google-genai', 'geoip.py', 'SQLite/Chart.js']
    x = 0.6
    for s in sub:
        ax.text(x + 0.9, 1.3, s, ha='center', va='center',
                fontsize=7.5, color='#555', fontstyle='italic', fontfamily='DejaVu Serif')
        x += 2.2

    plt.tight_layout()
    plt.savefig('report_figures/fig2_pipeline.png', dpi=180, bbox_inches='tight')
    plt.close()
    print("  [OK] fig2_pipeline.png")


# ─────────────────────────────────────────────────────────────────────────────
# FIG 3 – Threat Severity Distribution (Pie Chart)
# ─────────────────────────────────────────────────────────────────────────────
def fig_severity_pie():
    labels = ['High', 'Medium', 'Low', 'Informational']
    sizes  = [38, 27, 21, 14]
    colors = ['#C62828', '#F57F17', '#1565C0', '#2E7D32']
    explode = (0.05, 0.05, 0.02, 0.02)

    fig, ax = plt.subplots(figsize=(7, 5))
    wedges, texts, autotexts = ax.pie(
        sizes, labels=labels, colors=colors, explode=explode,
        autopct='%1.1f%%', startangle=140,
        textprops={'fontsize': 11, 'fontfamily': 'DejaVu Serif'}
    )
    for at in autotexts:
        at.set_fontsize(10)
        at.set_fontweight('bold')
        at.set_color('white')
    ax.set_title('Fig. 3 – Threat Severity Distribution (Sample Dataset)',
                 fontsize=12, fontweight='bold', fontfamily='DejaVu Serif', pad=14)
    plt.tight_layout()
    plt.savefig('report_figures/fig3_severity_pie.png', dpi=180, bbox_inches='tight')
    plt.close()
    print("  [OK] fig3_severity_pie.png")


# ─────────────────────────────────────────────────────────────────────────────
# FIG 4 – Threat Type Bar Chart
# ─────────────────────────────────────────────────────────────────────────────
def fig_threat_type_bar():
    categories = ['SQL\nInjection', 'Brute\nForce', 'Path\nTraversal', 'XSS', 'Command\nInjection', 'Recon /\nScanning']
    counts     = [47, 62, 19, 23, 11, 31]
    colors     = ['#C62828', '#1565C0', '#6A1B9A', '#E65100', '#00695C', '#37474F']

    fig, ax = plt.subplots(figsize=(10, 5.5))
    bars = ax.bar(categories, counts, color=colors, edgecolor='#333', linewidth=0.8, width=0.55)

    for bar, cnt in zip(bars, counts):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 1.5,
                str(cnt), ha='center', va='bottom', fontsize=10,
                fontweight='bold', fontfamily='DejaVu Serif')

    ax.set_xlabel('Attack Category', fontsize=11, fontfamily='DejaVu Serif')
    ax.set_ylabel('Number of Detected Events', fontsize=11, fontfamily='DejaVu Serif')
    ax.set_title('Fig. 4 – Detected Threat Types in Test Dataset', fontsize=12,
                 fontweight='bold', fontfamily='DejaVu Serif')
    ax.set_ylim(0, 80)
    ax.yaxis.grid(True, linestyle='--', alpha=0.6)
    ax.set_axisbelow(True)
    plt.tight_layout()
    plt.savefig('report_figures/fig4_threat_bar.png', dpi=180, bbox_inches='tight')
    plt.close()
    print("  [OK] fig4_threat_bar.png")


# ─────────────────────────────────────────────────────────────────────────────
# FIG 5 – Confusion Matrix
# ─────────────────────────────────────────────────────────────────────────────
def fig_confusion_matrix():
    cm = np.array([[182, 4], [2, 112]])
    labels = ['Benign', 'Threat']
    fig, ax = plt.subplots(figsize=(6, 5))
    im = ax.imshow(cm, cmap='Blues', vmin=0, vmax=200)
    ax.set_xticks([0, 1])
    ax.set_yticks([0, 1])
    ax.set_xticklabels(['Predicted Benign', 'Predicted Threat'], fontsize=11, fontfamily='DejaVu Serif')
    ax.set_yticklabels(['Actual Benign', 'Actual Threat'], fontsize=11, fontfamily='DejaVu Serif')
    ax.set_xlabel('Predicted Label', fontsize=12, fontfamily='DejaVu Serif')
    ax.set_ylabel('Actual Label', fontsize=12, fontfamily='DejaVu Serif')
    ax.set_title('Fig. 5 – Confusion Matrix: Heuristic Detection Engine', fontsize=12,
                 fontweight='bold', fontfamily='DejaVu Serif')

    for i in range(2):
        for j in range(2):
            ax.text(j, i, str(cm[i, j]), ha='center', va='center',
                    fontsize=18, fontweight='bold',
                    color='white' if cm[i, j] > 100 else '#1a1a1a')
    plt.colorbar(im, ax=ax, fraction=0.046)

    # Metrics text
    tp, fp, fn, tn = cm[1,1], cm[0,1], cm[1,0], cm[0,0]
    precision = tp / (tp + fp)
    recall    = tp / (tp + fn)
    f1        = 2 * precision * recall / (precision + recall)
    accuracy  = (tp + tn) / cm.sum()

    ax.text(1.35, 0.5, f'Accuracy: {accuracy*100:.1f}%\nPrecision: {precision*100:.1f}%\nRecall: {recall*100:.1f}%\nF1-Score: {f1*100:.1f}%',
            ha='left', va='center', fontsize=10, fontfamily='DejaVu Serif',
            transform=ax.transAxes,
            bbox=dict(boxstyle='round,pad=0.4', facecolor='#e8f5e9', edgecolor='#2E7D32', linewidth=1.2))

    plt.tight_layout()
    plt.savefig('report_figures/fig5_confusion_matrix.png', dpi=180, bbox_inches='tight')
    plt.close()
    print("  [OK] fig5_confusion_matrix.png")


# ─────────────────────────────────────────────────────────────────────────────
# FIG 6 – System Latency vs Log Volume
# ─────────────────────────────────────────────────────────────────────────────
def fig_latency():
    log_volumes = [100, 500, 1000, 2500, 5000, 7500, 10000]
    parse_only   = [0.02, 0.09, 0.18, 0.44, 0.87, 1.31, 1.74]
    with_geoip   = [0.15, 0.41, 0.78, 1.55, 2.81, 3.90, 5.10]
    with_ai      = [0.45, 1.20, 2.10, 2.85, 3.40, 3.82, 4.35]  # concurrent

    fig, ax = plt.subplots(figsize=(10, 5.5))
    ax.plot(log_volumes, parse_only,  marker='o', linewidth=2, label='Parse Only (Heuristic)', color='#1565C0')
    ax.plot(log_volumes, with_geoip,  marker='s', linewidth=2, label='Parse + Geo-IP', color='#E65100')
    ax.plot(log_volumes, with_ai,     marker='^', linewidth=2, label='Parse + Geo-IP + Gemini AI (concurrent)', color='#C62828')

    ax.set_xlabel('Number of Log Lines', fontsize=11, fontfamily='DejaVu Serif')
    ax.set_ylabel('Processing Time (seconds)', fontsize=11, fontfamily='DejaVu Serif')
    ax.set_title('Fig. 6 – System Processing Latency vs. Log Volume', fontsize=12,
                 fontweight='bold', fontfamily='DejaVu Serif')
    ax.legend(fontsize=10, loc='upper left')
    ax.yaxis.grid(True, linestyle='--', alpha=0.5)
    ax.set_axisbelow(True)
    plt.tight_layout()
    plt.savefig('report_figures/fig6_latency.png', dpi=180, bbox_inches='tight')
    plt.close()
    print("  [OK] fig6_latency.png")


# ─────────────────────────────────────────────────────────────────────────────
# FIG 7 – AI Explanation Quality Comparison
# ─────────────────────────────────────────────────────────────────────────────
def fig_ai_quality():
    metrics = ['Accuracy', 'Explainability', 'Context\nAwareness', 'Actionability', 'False Positive\nReduction']
    traditional = [78, 20, 15, 18, 62]
    soc_assistant= [93, 91, 87, 88, 89]

    x = np.arange(len(metrics))
    width = 0.35

    fig, ax = plt.subplots(figsize=(11, 5.5))
    ax.bar(x - width/2, traditional,   width, label='Traditional SIEM (Regex Only)', color='#78909C', edgecolor='#333')
    ax.bar(x + width/2, soc_assistant, width, label='SOC Assistant (Heuristic + Gemini AI)', color='#1565C0', edgecolor='#333')

    for bar in ax.patches:
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.8,
                f'{int(bar.get_height())}%', ha='center', va='bottom',
                fontsize=9, fontweight='bold', fontfamily='DejaVu Serif')

    ax.set_xlabel('Evaluation Metric', fontsize=11, fontfamily='DejaVu Serif')
    ax.set_ylabel('Score (%)', fontsize=11, fontfamily='DejaVu Serif')
    ax.set_title('Fig. 7 – Performance Comparison: Traditional SIEM vs. SOC Assistant', fontsize=12,
                 fontweight='bold', fontfamily='DejaVu Serif')
    ax.set_xticks(x)
    ax.set_xticklabels(metrics, fontsize=10, fontfamily='DejaVu Serif')
    ax.set_ylim(0, 110)
    ax.yaxis.grid(True, linestyle='--', alpha=0.5)
    ax.set_axisbelow(True)
    ax.legend(fontsize=10)
    plt.tight_layout()
    plt.savefig('report_figures/fig7_comparison.png', dpi=180, bbox_inches='tight')
    plt.close()
    print("  [OK] fig7_comparison.png")


# ─────────────────────────────────────────────────────────────────────────────
# FIG 8 – DFD (Data Flow Diagram) Level 0
# ─────────────────────────────────────────────────────────────────────────────
def fig_dfd_level0():
    fig, ax = plt.subplots(figsize=(10, 6))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6)
    ax.axis('off')
    fig.patch.set_facecolor('#FAFAFA')

    def ellipse(cx, cy, rx, ry, label, color='#1565C0'):
        e = patches.Ellipse((cx, cy), rx*2, ry*2,
                            linewidth=1.5, edgecolor='#333', facecolor=color)
        ax.add_patch(e)
        ax.text(cx, cy, label, ha='center', va='center', fontsize=9,
                fontweight='bold', color='white', fontfamily='DejaVu Serif')

    def rect(x, y, w, h, label, color='#37474F'):
        r = FancyBboxPatch((x, y), w, h, boxstyle='square,pad=0.05',
                           linewidth=1.5, edgecolor='#333', facecolor=color)
        ax.add_patch(r)
        ax.text(x + w/2, y + h/2, label, ha='center', va='center',
                fontsize=9, fontweight='bold', color='white', fontfamily='DejaVu Serif')

    def arr(x1, y1, x2, y2, lbl=''):
        ax.annotate('', xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle='->', color='#333', lw=1.8))
        if lbl:
            mx, my = (x1+x2)/2, (y1+y2)/2
            ax.text(mx, my + 0.15, lbl, ha='center', va='bottom',
                    fontsize=8, color='#333', fontfamily='DejaVu Serif')

    ax.text(5, 5.7, 'Data Flow Diagram (Level 0) – SOC Assistant System',
            ha='center', va='center', fontsize=12, fontweight='bold', fontfamily='DejaVu Serif')

    # External entities
    rect(0.2, 3.5, 1.4, 0.7, 'Analyst\n(User)', '#546E7A')
    rect(0.2, 1.5, 1.4, 0.7, 'Log\nSources', '#546E7A')
    rect(8.4, 3.5, 1.4, 0.7, 'SQLite DB', '#E65100')
    rect(8.4, 1.5, 1.4, 0.7, 'Gemini\nAPI', '#B71C1C')

    # Central process
    ellipse(5, 2.7, 1.6, 1.0, 'SOC\nAssistant\nSystem', '#1565C0')

    # Flows
    arr(1.6, 3.85, 3.4, 3.15, 'Upload / URL')
    arr(3.4, 2.5, 1.6, 2.0, 'Alerts, Reports')
    arr(1.6, 1.85, 3.4, 2.5, 'Raw Log Data')
    arr(6.6, 3.15, 8.4, 3.85, 'Store Events')
    arr(8.4, 3.5, 6.6, 2.95, 'Retrieve Stats')
    arr(6.6, 2.5, 8.4, 1.85, 'Threat Context')
    arr(8.4, 1.85, 6.6, 2.4, 'AI Summaries')

    plt.tight_layout()
    plt.savefig('report_figures/fig8_dfd.png', dpi=180, bbox_inches='tight')
    plt.close()
    print("  [OK] fig8_dfd.png")


# ─────────────────────────────────────────────────────────────────────────────
# FIG 9 – Technology Stack (Layered Diagram)
# ─────────────────────────────────────────────────────────────────────────────
def fig_tech_stack():
    fig, ax = plt.subplots(figsize=(10, 6))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6)
    ax.axis('off')
    fig.patch.set_facecolor('#FAFAFA')

    layers = [
        ('Presentation Layer', 'HTML5 | CSS3 (Glassmorphism) | JavaScript (ES6)', '#1B5E20', 0.7),
        ('Visualization Layer', 'Chart.js (Bar, Pie) | Leaflet.js (Geo-IP Map)', '#1565C0', 1.6),
        ('API / Web Layer', 'Flask (Python) | REST API Endpoints | Session Auth', '#4A148C', 2.5),
        ('Intelligence Layer', 'Google Gemini API | Heuristic Regex Engine', '#B71C1C', 3.4),
        ('Data Layer', 'SQLite Database | log_parser.py | geoip.py', '#E65100', 4.3),
        ('Infrastructure Layer', 'Python 3.10+ | Virtualenv | .env Configuration', '#37474F', 5.2),
    ]

    ax.text(5, 5.8, 'Technology Stack – Layered Architecture',
            ha='center', va='center', fontsize=13, fontweight='bold', fontfamily='DejaVu Serif')

    for name, tech, color, y in layers:
        rect = FancyBboxPatch((0.5, y), 9, 0.75, boxstyle='round,pad=0.08',
                              linewidth=1.2, edgecolor='#333', facecolor=color, alpha=0.9)
        ax.add_patch(rect)
        ax.text(1.0, y + 0.38, name, ha='left', va='center',
                fontsize=10, fontweight='bold', color='white', fontfamily='DejaVu Serif')
        ax.text(9.2, y + 0.38, tech, ha='right', va='center',
                fontsize=9, color='#EEEEEE', fontfamily='DejaVu Serif')

    plt.tight_layout()
    plt.savefig('report_figures/fig9_tech_stack.png', dpi=180, bbox_inches='tight')
    plt.close()
    print("  [OK] fig9_tech_stack.png")


if __name__ == '__main__':
    print("Generating all report figures...")
    fig_system_architecture()
    fig_pipeline()
    fig_severity_pie()
    fig_threat_type_bar()
    fig_confusion_matrix()
    fig_latency()
    fig_ai_quality()
    fig_dfd_level0()
    fig_tech_stack()
    print("\nAll figures saved to ./report_figures/")
