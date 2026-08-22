# ============================================
# PROJETO: Análise de Custo de Estoque por Filial
# Script: EDA + Gráficos Automáticos + Excel
# Empresa: LogBrasil Distribuidora
# Autor: Gabriel Ramos Cruz
# ============================================

import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import seaborn as sns
import pymysql
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

# ============================================
# CONFIGURAÇÕES VISUAIS
# ============================================
plt.rcParams.update({
    'figure.facecolor': '#1e1e2e',
    'axes.facecolor':   '#1e1e2e',
    'axes.edgecolor':   '#444466',
    'axes.labelcolor':  '#ccccdd',
    'xtick.color':      '#ccccdd',
    'ytick.color':      '#ccccdd',
    'text.color':       '#ccccdd',
    'grid.color':       '#333355',
    'grid.linestyle':   '--',
    'grid.alpha':       0.4,
    'font.family':      'DejaVu Sans',
    'font.size':        11,
})

VERDE    = '#00d68f'
AZUL     = '#3b8bff'
ROXO     = '#a78bfa'
LARANJA  = '#f59e0b'
VERMELHO = '#ef4444'
CORES    = [VERDE, AZUL, ROXO, LARANJA, VERMELHO, '#06b6d4', '#ec4899', '#84cc16']

os.makedirs('graficos', exist_ok=True)
os.makedirs('dados',    exist_ok=True)
print("📁 Pastas criadas: graficos/ e dados/")

# ============================================
# CONEXÃO
# ============================================
conn = pymysql.connect(
    host='localhost',
    user='root',
    password='',        # sua senha aqui
    database='logbrasil',
    charset='utf8mb4'
)
print("✅ Conectado ao banco logbrasil!\n")

# ============================================
# EXTRAÇÃO DOS DADOS
# ============================================

# Base principal — estoque mensal completo
df = pd.read_sql("""
    SELECT
        e.mes_referencia,
        f.filial_id,
        f.nome        AS filial,
        f.cidade,
        f.estado,
        r.nome        AS regiao,
        p.nome        AS produto,
        p.categoria,
        p.unidade,
        e.quantidade,
        e.custo_unitario,
        e.custo_total
    FROM estoque e
    JOIN filiais  f ON e.filial_id  = f.filial_id
    JOIN produtos p ON e.produto_id = p.produto_id
    JOIN regioes  r ON f.regiao_id  = r.regiao_id
    ORDER BY e.mes_referencia, f.filial_id, p.nome
""", conn, parse_dates=['mes_referencia'])

# Movimentações
df_mov = pd.read_sql("""
    SELECT
        m.data_movimentacao,
        f.nome   AS filial,
        f.estado,
        r.nome   AS regiao,
        p.nome   AS produto,
        p.categoria,
        m.tipo,
        m.quantidade,
        m.custo_unitario,
        m.custo_movimentacao
    FROM movimentacoes m
    JOIN filiais  f ON m.filial_id  = f.filial_id
    JOIN produtos p ON m.produto_id = p.produto_id
    JOIN regioes  r ON f.regiao_id  = r.regiao_id
    ORDER BY m.data_movimentacao
""", conn, parse_dates=['data_movimentacao'])

conn.close()
print(f"✅ Dados carregados:")
print(f"   Estoque:         {len(df):,} registros")
print(f"   Movimentações:   {len(df_mov):,} registros\n")

# ============================================
# GRÁFICO 1 — CUSTO TOTAL POR FILIAL
# ============================================
print("📊 Gerando gráfico 1 — Custo Total por Filial...")

custo_filial = (df.groupby('filial')['custo_total']
                  .sum()
                  .sort_values(ascending=True)
                  .reset_index())

fig, ax = plt.subplots(figsize=(12, 8))
cores_barras = [VERDE if v < custo_filial['custo_total'].quantile(0.33)
                else LARANJA if v < custo_filial['custo_total'].quantile(0.66)
                else VERMELHO
                for v in custo_filial['custo_total']]

bars = ax.barh(custo_filial['filial'], custo_filial['custo_total'] / 1e6,
               color=cores_barras, edgecolor='none', height=0.65)

for bar, val in zip(bars, custo_filial['custo_total']):
    ax.text(val / 1e6 + 0.02, bar.get_y() + bar.get_height() / 2,
            f'R$ {val/1e6:.1f}M', va='center', fontsize=9, color='white')

ax.set_title('Custo Total de Estoque por Filial (Acumulado 12 meses)',
             fontsize=14, fontweight='bold', color='white', pad=15)
ax.set_xlabel('Custo Total (R$ Milhões)', color='#aaaacc')
ax.grid(axis='x', alpha=0.3)

from matplotlib.patches import Patch
legend = [Patch(facecolor=VERDE, label='Baixo custo'),
          Patch(facecolor=LARANJA, label='Custo médio'),
          Patch(facecolor=VERMELHO, label='Alto custo')]
ax.legend(handles=legend, facecolor='#2a2a3e', edgecolor='#444466', labelcolor='white')
plt.tight_layout()
plt.savefig('graficos/01_custo_por_filial.png', dpi=150, bbox_inches='tight', facecolor='#1e1e2e')
plt.close()
print("   ✅ graficos/01_custo_por_filial.png")

# ============================================
# GRÁFICO 2 — CUSTO TOTAL POR REGIÃO
# ============================================
print("📊 Gerando gráfico 2 — Custo Total por Região...")

custo_regiao = (df.groupby('regiao')['custo_total']
                  .sum()
                  .sort_values(ascending=False)
                  .reset_index())

fig, axes = plt.subplots(1, 2, figsize=(13, 5))
fig.suptitle('Custo de Estoque por Região', fontsize=14, fontweight='bold', color='white')

axes[0].pie(custo_regiao['custo_total'], labels=custo_regiao['regiao'],
            colors=CORES[:5], autopct='%1.1f%%', startangle=90,
            wedgeprops={'edgecolor': '#1e1e2e', 'linewidth': 2},
            textprops={'color': 'white', 'fontsize': 10})
axes[0].set_title('Distribuição por Região', color='white')

bars = axes[1].bar(custo_regiao['regiao'], custo_regiao['custo_total'] / 1e6,
                   color=CORES[:5], edgecolor='none', width=0.6)
for bar, val in zip(bars, custo_regiao['custo_total']):
    axes[1].text(bar.get_x() + bar.get_width() / 2, val / 1e6 + 0.1,
                 f'R$ {val/1e6:.1f}M', ha='center', fontsize=9, color='white')
axes[1].set_ylabel('R$ Milhões', color='#aaaacc')
axes[1].set_title('Custo Total (R$ M)', color='white')
axes[1].grid(axis='y', alpha=0.3)

plt.tight_layout()
plt.savefig('graficos/02_custo_por_regiao.png', dpi=150, bbox_inches='tight', facecolor='#1e1e2e')
plt.close()
print("   ✅ graficos/02_custo_por_regiao.png")

# ============================================
# GRÁFICO 3 — EVOLUÇÃO MENSAL DO CUSTO
# ============================================
print("📊 Gerando gráfico 3 — Evolução Mensal do Custo...")

custo_mensal = (df.groupby(['mes_referencia', 'regiao'])['custo_total']
                  .sum()
                  .reset_index())

fig, ax = plt.subplots(figsize=(13, 6))
for i, regiao in enumerate(custo_mensal['regiao'].unique()):
    subset = custo_mensal[custo_mensal['regiao'] == regiao]
    ax.plot(subset['mes_referencia'], subset['custo_total'] / 1e6,
            marker='o', linewidth=2, color=CORES[i], label=regiao, markersize=5)

ax.set_title('Evolução Mensal do Custo de Estoque por Região (2024)',
             fontsize=14, fontweight='bold', color='white', pad=15)
ax.set_ylabel('Custo Total (R$ Milhões)', color='#aaaacc')
ax.set_xlabel('Mês', color='#aaaacc')
ax.legend(facecolor='#2a2a3e', edgecolor='#444466', labelcolor='white')
ax.grid(alpha=0.3)
ax.xaxis.set_major_formatter(plt.matplotlib.dates.DateFormatter('%b/%y'))
plt.tight_layout()
plt.savefig('graficos/03_evolucao_mensal.png', dpi=150, bbox_inches='tight', facecolor='#1e1e2e')
plt.close()
print("   ✅ graficos/03_evolucao_mensal.png")

# ============================================
# GRÁFICO 4 — CUSTO POR CATEGORIA DE PRODUTO
# ============================================
print("📊 Gerando gráfico 4 — Custo por Categoria...")

custo_cat = (df.groupby('categoria')['custo_total']
               .sum()
               .sort_values(ascending=True)
               .reset_index())

fig, ax = plt.subplots(figsize=(11, 6))
bars = ax.barh(custo_cat['categoria'], custo_cat['custo_total'] / 1e6,
               color=CORES[:len(custo_cat)], edgecolor='none', height=0.6)
for bar, val in zip(bars, custo_cat['custo_total']):
    ax.text(val / 1e6 + 0.05, bar.get_y() + bar.get_height() / 2,
            f'R$ {val/1e6:.1f}M', va='center', fontsize=9, color='white')
ax.set_title('Custo Total de Estoque por Categoria de Produto',
             fontsize=14, fontweight='bold', color='white', pad=15)
ax.set_xlabel('Custo Total (R$ Milhões)', color='#aaaacc')
ax.grid(axis='x', alpha=0.3)
plt.tight_layout()
plt.savefig('graficos/04_custo_por_categoria.png', dpi=150, bbox_inches='tight', facecolor='#1e1e2e')
plt.close()
print("   ✅ graficos/04_custo_por_categoria.png")

# ============================================
# GRÁFICO 5 — TOP 10 PRODUTOS MAIS CUSTOSOS
# ============================================
print("📊 Gerando gráfico 5 — Top 10 Produtos...")

top_prod = (df.groupby(['produto', 'categoria'])['custo_total']
              .sum()
              .sort_values(ascending=True)
              .tail(10)
              .reset_index())

cores_prod = [AZUL if c == 'Eletrônicos' else VERDE for c in top_prod['categoria']]

fig, ax = plt.subplots(figsize=(12, 6))
bars = ax.barh(top_prod['produto'], top_prod['custo_total'] / 1e6,
               color=cores_prod, edgecolor='none', height=0.6)
for bar, val in zip(bars, top_prod['custo_total']):
    ax.text(val / 1e6 + 0.02, bar.get_y() + bar.get_height() / 2,
            f'R$ {val/1e6:.2f}M', va='center', fontsize=9, color='white')
ax.set_title('Top 10 Produtos com Maior Custo de Estoque',
             fontsize=14, fontweight='bold', color='white', pad=15)
ax.set_xlabel('Custo Total (R$ Milhões)', color='#aaaacc')
ax.grid(axis='x', alpha=0.3)
plt.tight_layout()
plt.savefig('graficos/05_top10_produtos.png', dpi=150, bbox_inches='tight', facecolor='#1e1e2e')
plt.close()
print("   ✅ graficos/05_top10_produtos.png")

# ============================================
# GRÁFICO 6 — SAZONALIDADE (CUSTO MENSAL TOTAL)
# ============================================
print("📊 Gerando gráfico 6 — Sazonalidade...")

sazon = (df.groupby('mes_referencia')['custo_total']
           .sum()
           .reset_index())
sazon['mes'] = sazon['mes_referencia'].dt.strftime('%b')

fig, ax = plt.subplots(figsize=(12, 5))
bars = ax.bar(sazon['mes'], sazon['custo_total'] / 1e6,
              color=VERDE, edgecolor='none', width=0.6)
media = sazon['custo_total'].mean() / 1e6
ax.axhline(media, color=VERMELHO, linestyle='--', linewidth=1.5, label=f'Média: R$ {media:.1f}M')
for bar, val in zip(bars, sazon['custo_total']):
    ax.text(bar.get_x() + bar.get_width() / 2, val / 1e6 + 0.05,
            f'R$ {val/1e6:.1f}M', ha='center', fontsize=9, color='white')
ax.set_title('Sazonalidade — Custo Total Mensal de Estoque (2024)',
             fontsize=14, fontweight='bold', color='white', pad=15)
ax.set_ylabel('Custo Total (R$ Milhões)', color='#aaaacc')
ax.legend(facecolor='#2a2a3e', edgecolor='#444466', labelcolor='white')
ax.grid(axis='y', alpha=0.3)
plt.tight_layout()
plt.savefig('graficos/06_sazonalidade.png', dpi=150, bbox_inches='tight', facecolor='#1e1e2e')
plt.close()
print("   ✅ graficos/06_sazonalidade.png")

# ============================================
# GRÁFICO 7 — MOVIMENTAÇÕES POR TIPO
# ============================================
print("📊 Gerando gráfico 7 — Movimentações por Tipo...")

mov_tipo = df_mov.groupby('tipo')['custo_movimentacao'].sum().reset_index()
mov_regiao = df_mov.groupby('regiao')['custo_movimentacao'].sum().sort_values(ascending=False).reset_index()

fig, axes = plt.subplots(1, 2, figsize=(13, 5))
fig.suptitle('Análise de Movimentações de Estoque', fontsize=14, fontweight='bold', color='white')

axes[0].pie(mov_tipo['custo_movimentacao'], labels=mov_tipo['tipo'],
            colors=CORES[:4], autopct='%1.1f%%', startangle=90,
            wedgeprops={'edgecolor': '#1e1e2e', 'linewidth': 2},
            textprops={'color': 'white', 'fontsize': 10})
axes[0].set_title('Custo por Tipo de Movimentação', color='white')

bars = axes[1].bar(mov_regiao['regiao'], mov_regiao['custo_movimentacao'] / 1e6,
                   color=CORES[:5], edgecolor='none', width=0.6)
for bar, val in zip(bars, mov_regiao['custo_movimentacao']):
    axes[1].text(bar.get_x() + bar.get_width() / 2, val / 1e6 + 0.05,
                 f'R$ {val/1e6:.1f}M', ha='center', fontsize=9, color='white')
axes[1].set_title('Custo de Movimentação por Região', color='white')
axes[1].set_ylabel('R$ Milhões', color='#aaaacc')
axes[1].grid(axis='y', alpha=0.3)

plt.tight_layout()
plt.savefig('graficos/07_movimentacoes.png', dpi=150, bbox_inches='tight', facecolor='#1e1e2e')
plt.close()
print("   ✅ graficos/07_movimentacoes.png")

# ============================================
# EXPORTAR EXCEL PARA POWER BI
# ============================================
print("\n📗 Exportando Excel para Power BI...")

ACCENT   = '1a56a0'
BRANCO   = 'FFFFFF'
CINZA    = 'f0f4ff'

def formatar_header(ws, cor_bg=ACCENT):
    for cell in ws[1]:
        cell.fill      = PatternFill('solid', fgColor=cor_bg)
        cell.font      = Font(bold=True, color=BRANCO, size=10, name='Calibri')
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[1].height = 28

def formatar_linhas(ws, cor_par=CINZA):
    lado = Side(style='thin', color='CCCCCC')
    borda = Border(left=lado, right=lado, top=lado, bottom=lado)
    for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        for cell in row:
            cell.border    = borda
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.font      = Font(size=9, name='Calibri')
            if row_idx % 2 == 0:
                cell.fill = PatternFill('solid', fgColor=cor_par)

def ajustar_cols(ws):
    for col in ws.columns:
        max_len = max((len(str(c.value)) for c in col if c.value), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 3, 35)

arquivo = 'dados/logbrasil_powerbi.xlsx'

# KPIs por filial
kpi_filial = df.groupby(['filial', 'cidade', 'estado', 'regiao']).agg(
    custo_total=('custo_total', 'sum'),
    quantidade_total=('quantidade', 'sum'),
    custo_medio_mensal=('custo_total', lambda x: x.sum() / 12),
    ticket_medio_produto=('custo_unitario', 'mean')
).round(2).reset_index()

# KPIs por categoria
kpi_categoria = df.groupby(['categoria']).agg(
    custo_total=('custo_total', 'sum'),
    quantidade_total=('quantidade', 'sum'),
    custo_medio=('custo_unitario', 'mean')
).round(2).reset_index()

# Evolução mensal
evolucao = df.groupby(['mes_referencia', 'regiao', 'filial']).agg(
    custo_total=('custo_total', 'sum'),
    quantidade_total=('quantidade', 'sum')
).round(2).reset_index()
evolucao['mes_referencia'] = evolucao['mes_referencia'].dt.strftime('%Y-%m-%d')

# Top produtos
top_produtos = (df.groupby(['produto', 'categoria']).agg(
    custo_total=('custo_total', 'sum'),
    quantidade_total=('quantidade', 'sum'),
    custo_medio=('custo_unitario', 'mean')
).round(2).reset_index().sort_values('custo_total', ascending=False))

with pd.ExcelWriter(arquivo, engine='openpyxl') as writer:
    df.to_excel(writer,           sheet_name='Base Completa',     index=False)
    kpi_filial.to_excel(writer,   sheet_name='KPI Filiais',        index=False)
    kpi_categoria.to_excel(writer,sheet_name='KPI Categorias',     index=False)
    evolucao.to_excel(writer,     sheet_name='Evolução Mensal',    index=False)
    top_produtos.to_excel(writer, sheet_name='Top Produtos',       index=False)
    df_mov.to_excel(writer,       sheet_name='Movimentações',      index=False)

wb = openpyxl.load_workbook(arquivo)
cores_abas = {
    'Base Completa':  '1a56a0',
    'KPI Filiais':    '16a085',
    'KPI Categorias': '8e44ad',
    'Evolução Mensal':'c0392b',
    'Top Produtos':   'e67e22',
    'Movimentações':  '2c3e50',
}
for aba, cor in cores_abas.items():
    ws = wb[aba]
    formatar_header(ws, cor)
    formatar_linhas(ws)
    ajustar_cols(ws)
    ws.freeze_panes = 'A2'

wb.save(arquivo)
print(f"   ✅ {arquivo}")

# ============================================
# RESUMO FINAL
# ============================================
custo_total = df['custo_total'].sum()
custo_medio_mensal = custo_total / 12
filial_mais_cara = kpi_filial.loc[kpi_filial['custo_total'].idxmax(), 'filial']
filial_mais_barata = kpi_filial.loc[kpi_filial['custo_total'].idxmin(), 'filial']
cat_mais_cara = kpi_categoria.loc[kpi_categoria['custo_total'].idxmax(), 'categoria']

print(f"\n{'='*55}")
print(f"✅ ANÁLISE CONCLUÍDA — 7 GRÁFICOS + EXCEL GERADOS")
print(f"{'='*55}")
print(f"\n📊 RESUMO EXECUTIVO — LogBrasil Distribuidora:")
print(f"   Custo total anual        : R$ {custo_total:>15,.2f}")
print(f"   Custo médio mensal       : R$ {custo_medio_mensal:>15,.2f}")
print(f"   Filial mais cara         : {filial_mais_cara}")
print(f"   Filial mais barata       : {filial_mais_barata}")
print(f"   Categoria mais custosa   : {cat_mais_cara}")
print(f"\n📁 Arquivos gerados:")
print(f"   graficos/ → 7 gráficos PNG")
print(f"   dados/logbrasil_powerbi.xlsx → 6 abas para Power BI")
print(f"{'='*55}")