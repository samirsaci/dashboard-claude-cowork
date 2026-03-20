import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np

df = pd.read_csv('/sessions/eager-serene-cerf/abc_data.csv')
summary = pd.read_csv('/sessions/eager-serene-cerf/abc_summary.csv')

fig, ax1 = plt.subplots(figsize=(16, 8))

n = len(df)
x = np.arange(n)
colors = df['CLASS'].map({'A': '#2196F3', 'B': '#FF9800', 'C': '#9E9E9E'}).values

ax1.bar(x, df['PCT_TO'].values, color=colors, width=1.0, edgecolor='none', alpha=0.85)
ax1.set_xlabel('Items (ranked by turnover)', fontsize=13, fontweight='bold')
ax1.set_ylabel('% of Total Turnover', fontsize=13, fontweight='bold', color='#333')
ax1.set_xlim(-0.5, n - 0.5)
ax1.set_ylim(0, df['PCT_TO'].max() * 1.15)
ax1.tick_params(axis='y', labelcolor='#333')

ax2 = ax1.twinx()
ax2.plot(x, df['CUM_PCT'].values, color='#D32F2F', linewidth=2.5, label='Cumulative %')
ax2.set_ylabel('Cumulative % of Turnover', fontsize=13, fontweight='bold', color='#D32F2F')
ax2.set_ylim(0, 105)
ax2.tick_params(axis='y', labelcolor='#D32F2F')

# Threshold lines
a_count = (df['CLASS'] == 'A').sum()
b_count = (df['CLASS'] == 'B').sum()
ab_count = a_count + b_count

ax2.axhline(y=80, color='#2196F3', linestyle='--', linewidth=1.2, alpha=0.7)
ax2.axhline(y=95, color='#FF9800', linestyle='--', linewidth=1.2, alpha=0.7)

ax2.axvline(x=a_count - 0.5, color='#2196F3', linestyle='--', linewidth=1.2, alpha=0.7)
ax2.axvline(x=ab_count - 0.5, color='#FF9800', linestyle='--', linewidth=1.2, alpha=0.7)

# Labels for zones
a_pct_items = a_count / n * 100
b_pct_items = b_count / n * 100
c_pct_items = (n - ab_count) / n * 100

ax2.text(a_count / 2, 102, f'A\n{a_count} items ({a_pct_items:.1f}%)\n~80% revenue',
         ha='center', va='top', fontsize=10, fontweight='bold', color='#1565C0')
ax2.text(a_count + b_count / 2, 102, f'B\n{b_count} items ({b_pct_items:.1f}%)\n~15% revenue',
         ha='center', va='top', fontsize=10, fontweight='bold', color='#E65100')
ax2.text(ab_count + (n - ab_count) / 2, 102, f'C\n{n - ab_count} items ({c_pct_items:.1f}%)\n~5% revenue',
         ha='center', va='top', fontsize=10, fontweight='bold', color='#616161')

# Legend
from matplotlib.patches import Patch
legend_elements = [
    Patch(facecolor='#2196F3', label=f'Class A ({a_count} items)'),
    Patch(facecolor='#FF9800', label=f'Class B ({b_count} items)'),
    Patch(facecolor='#9E9E9E', label=f'Class C ({n - ab_count} items)'),
    plt.Line2D([0], [0], color='#D32F2F', linewidth=2.5, label='Cumulative %')
]
ax1.legend(handles=legend_elements, loc='center right', fontsize=11, framealpha=0.9)

ax1.set_xticks([])
ax1.grid(axis='y', alpha=0.3)
ax2.yaxis.set_major_formatter(mticker.PercentFormatter())

plt.title('ABC Analysis — Pareto Chart (Turnover)', fontsize=16, fontweight='bold', pad=20)
plt.tight_layout()
plt.savefig('/sessions/eager-serene-cerf/mnt/outputs/pareto_chart.png', dpi=180, bbox_inches='tight')
print("Pareto chart saved.")
