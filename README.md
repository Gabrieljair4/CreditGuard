# CreditGuard
é um gestor de risco para carteiras de renda fixa privada. Monitora concentração por emissor, conglomerado e setor, exposição unsecured e rating baixo. Simula aportes por código de ativo, alerta sobre estouro de limites e gera dashboard em Excel. Ideal para manter diversificação saudável antes de executar ordens.

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
=============================================================
GESTOR DE RISCO E CONCENTRAÇÃO DE EMISSORES - RF PRIVADA
=============================================================
"""

from __future__ import annotations

import os
from typing import Optional

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ═══════════════════════ CONFIGURAÇÃO DE LIMITES ═══════════════════════
LIMITES = {
    'max_por_emissor':      0.10,
    'max_por_conglomerado': 0.15,
    'max_por_setor':        0.25,
    'max_por_ativo':        0.05,
    'max_unsecured':        0.40,
    'max_rating_baixo':     0.20,
    'min_emissores':        10,
}

RATINGS_BAIXOS = {'BB+', 'BB', 'BB-', 'B+', 'B', 'B-',
                  'CCC+', 'CCC', 'CCC-', 'CC', 'C', 'D'}


# ═══════════════════════ CATÁLOGO DE ATIVOS ═══════════════════════
CATALOGO_ATIVOS = {
    # Energia / Petróleo
    'PETR25': {'emissor':'Petrobras','conglomerado':'Petrobras','setor':'Energia','garantia':'Quirografária','rating':'AAA','vencimento':'2026-05-15','taxa':0.065},
    'PETR27': {'emissor':'Petrobras','conglomerado':'Petrobras','setor':'Energia','garantia':'Quirografária','rating':'AAA','vencimento':'2027-08-20','taxa':0.067},
    'ELET27': {'emissor':'Eletrobras','conglomerado':'Eletrobras','setor':'Energia','garantia':'Quirografária','rating':'AA+','vencimento':'2027-03-10','taxa':0.071},
    'ENGI28': {'emissor':'Engie','conglomerado':'Engie','setor':'Energia','garantia':'Quirografária','rating':'AAA','vencimento':'2028-06-01','taxa':0.066},
    'RAIZ30': {'emissor':'Raízen','conglomerado':'Raízen','setor':'Energia','garantia':'Quirografária','rating':'AA','vencimento':'2030-01-15','taxa':0.073},
    # Mineração / Siderurgia
    'VALE28': {'emissor':'Vale','conglomerado':'Vale','setor':'Mineração','garantia':'Quirografária','rating':'AAA','vencimento':'2028-11-20','taxa':0.062},
    'CSNA25': {'emissor':'CSN','conglomerado':'CSN','setor':'Siderurgia','garantia':'Quirografária','rating':'BBB-','vencimento':'2025-08-10','taxa':0.092},
    'CSNM27': {'emissor':'CSN Mineração','conglomerado':'CSN','setor':'Mineração','garantia':'Quirografária','rating':'BBB','vencimento':'2027-03-15','taxa':0.095},
    'GGBR27': {'emissor':'Gerdau','conglomerado':'Gerdau','setor':'Siderurgia','garantia':'Quirografária','rating':'AA','vencimento':'2027-07-15','taxa':0.072},
    # Papel e Celulose
    'SUZB25': {'emissor':'Suzano','conglomerado':'Suzano','setor':'Papel e Celulose','garantia':'Quirografária','rating':'AAA','vencimento':'2025-09-01','taxa':0.060},
    'KLBN27': {'emissor':'Klabin','conglomerado':'Klabin','setor':'Papel e Celulose','garantia':'Real (Debênture)','rating':'AA+','vencimento':'2027-02-25','taxa':0.069},
    # Varejo / Consumo
    'LREN26': {'emissor':'Lojas Renner','conglomerado':'Renner','setor':'Varejo','garantia':'Quirografária','rating':'AA+','vencimento':'2026-12-01','taxa':0.068},
    'MGLU28': {'emissor':'Magazine Luiza','conglomerado':'Magalu','setor':'Varejo','garantia':'Quirografária','rating':'A+','vencimento':'2028-04-20','taxa':0.085},
    'ABEV27': {'emissor':'Ambev','conglomerado':'AB InBev','setor':'Bebidas','garantia':'Quirografária','rating':'AAA','vencimento':'2027-04-10','taxa':0.059},
    # Saneamento
    'SBSP30': {'emissor':'Sabesp','conglomerado':'Sabesp','setor':'Saneamento','garantia':'Real (CRI)','rating':'AAA','vencimento':'2030-01-15','taxa':0.058},
    'CSAN28': {'emissor':'Companhia de Saneamento','conglomerado':'CS','setor':'Saneamento','garantia':'Real (Debênture)','rating':'AA','vencimento':'2028-09-05','taxa':0.070},
    # Financeiro
    'ITAU27': {'emissor':'Itaú','conglomerado':'Itaú Unibanco','setor':'Financeiro','garantia':'Quirografária','rating':'AAA','vencimento':'2027-06-30','taxa':0.064},
    'BBDC26': {'emissor':'Bradesco','conglomerado':'Bradesco','setor':'Financeiro','garantia':'Quirografária','rating':'AAA','vencimento':'2026-10-10','taxa':0.063},
    'BBAS27': {'emissor':'Banco do Brasil','conglomerado':'BB','setor':'Financeiro','garantia':'Quirografária','rating':'AA','vencimento':'2027-02-15','taxa':0.067},
    # Telecom
    'VIVT26': {'emissor':'Vivo','conglomerado':'Telefônica','setor':'Telecom','garantia':'Quirografária','rating':'AAA','vencimento':'2026-08-05','taxa':0.061},
    'TIMB28': {'emissor':'TIM','conglomerado':'TIM','setor':'Telecom','garantia':'Quirografária','rating':'AA','vencimento':'2028-12-01','taxa':0.070},
}


# ═══════════════════════ CARTEIRA DE EXEMPLO ═══════════════════════
CARTEIRA_SAMPLE = pd.DataFrame([
    {'ativo':'PETR25','emissor':'Petrobras','conglomerado':'Petrobras','setor':'Energia','garantia':'Quirografária','rating':'AAA','valor':50000,'vencimento':'2026-05-15','taxa':0.065},
    {'ativo':'VALE28','emissor':'Vale','conglomerado':'Vale','setor':'Mineração','garantia':'Quirografária','rating':'AAA','valor':40000,'vencimento':'2028-11-20','taxa':0.062},
    {'ativo':'ELET27','emissor':'Eletrobras','conglomerado':'Eletrobras','setor':'Energia','garantia':'Quirografária','rating':'AA+','valor':35000,'vencimento':'2027-03-10','taxa':0.071},
    {'ativo':'SUZB25','emissor':'Suzano','conglomerado':'Suzano','setor':'Papel e Celulose','garantia':'Quirografária','rating':'AAA','valor':30000,'vencimento':'2025-09-01','taxa':0.060},
    {'ativo':'GGBR27','emissor':'Gerdau','conglomerado':'Gerdau','setor':'Siderurgia','garantia':'Quirografária','rating':'AA','valor':25000,'vencimento':'2027-07-15','taxa':0.072},
    {'ativo':'LREN26','emissor':'Lojas Renner','conglomerado':'Renner','setor':'Varejo','garantia':'Quirografária','rating':'AA+','valor':20000,'vencimento':'2026-12-01','taxa':0.068},
    {'ativo':'MGLU28','emissor':'Magazine Luiza','conglomerado':'Magalu','setor':'Varejo','garantia':'Quirografária','rating':'A+','valor':15000,'vencimento':'2028-04-20','taxa':0.085},
    {'ativo':'CSNA25','emissor':'CSN','conglomerado':'CSN','setor':'Siderurgia','garantia':'Quirografária','rating':'BBB-','valor':12000,'vencimento':'2025-08-10','taxa':0.092},
    {'ativo':'SBSP30','emissor':'Sabesp','conglomerado':'Sabesp','setor':'Saneamento','garantia':'Real (CRI)','rating':'AAA','valor':28000,'vencimento':'2030-01-15','taxa':0.058},
    {'ativo':'ITAU27','emissor':'Itaú','conglomerado':'Itaú Unibanco','setor':'Financeiro','garantia':'Quirografária','rating':'AAA','valor':45000,'vencimento':'2027-06-30','taxa':0.064},
    {'ativo':'BBDC26','emissor':'Bradesco','conglomerado':'Bradesco','setor':'Financeiro','garantia':'Quirografária','rating':'AAA','valor':40000,'vencimento':'2026-10-10','taxa':0.063},
    {'ativo':'KLBN27','emissor':'Klabin','conglomerado':'Klabin','setor':'Papel e Celulose','garantia':'Real (Debênture)','rating':'AA+','valor':22000,'vencimento':'2027-02-25','taxa':0.069},
    {'ativo':'VIVT26','emissor':'Vivo','conglomerado':'Telefônica','setor':'Telecom','garantia':'Quirografária','rating':'AAA','valor':18000,'vencimento':'2026-08-05','taxa':0.061},
    {'ativo':'CSNM27','emissor':'CSN Mineração','conglomerado':'CSN','setor':'Mineração','garantia':'Quirografária','rating':'BBB','valor':10000,'vencimento':'2027-03-15','taxa':0.095},
])


# ═══════════════════════ UTILITÁRIOS ═══════════════════════
def parse_valor(txt: str) -> float:
    s = txt.strip().replace('R$', '').replace(' ', '')
    if not s:
        raise ValueError('Valor vazio')
    if ',' in s:
        s = s.replace('.', '').replace(',', '.')
    return float(s)


def classificar(pct: float, limite: float) -> tuple[str, str]:
    if limite <= 0:
        return 'OK', 'C6EFCE'
    ratio = pct / limite
    if ratio >= 1.0:
        return 'CRÍTICO', 'FFC7CE'
    if ratio >= 0.85:
        return 'ATENÇÃO', 'FFEB9C'
    return 'OK', 'C6EFCE'


# ═══════════════════════ CARREGAMENTO ═══════════════════════
def carregar_carteira(caminho_excel: Optional[str] = None, aba: str = 'Carteira') -> pd.DataFrame:
    if caminho_excel and os.path.exists(caminho_excel):
        df = pd.read_excel(caminho_excel, sheet_name=aba)
        print(f"✔ Carteira carregada: '{caminho_excel}' ({len(df)} ativos)")
        return df
    print("ℹ Nenhum arquivo informado – usando carteira de exemplo.\n")
    return CARTEIRA_SAMPLE.copy()


# ═══════════════════════ MÉTRICAS ═══════════════════════
def calcular_metricas(df: pd.DataFrame) -> dict:
    total = float(df['valor'].sum())
    if total <= 0:
        raise ValueError("Carteira vazia ou com valor total zero.")

    pct = lambda s: (s / total).sort_values(ascending=False)

    por_emissor      = pct(df.groupby('emissor')['valor'].sum())
    por_conglomerado = pct(df.groupby('conglomerado')['valor'].sum())
    por_setor        = pct(df.groupby('setor')['valor'].sum())
    por_ativo        = pct(df.groupby('ativo')['valor'].sum())

    unsec_mask = df['garantia'].astype(str).str.lower().str.contains('quirograf', na=False)
    valor_unsec = float(df.loc[unsec_mask, 'valor'].sum())

    rat_baixo_mask = df['rating'].isin(RATINGS_BAIXOS)
    valor_rat_baixo = float(df.loc[rat_baixo_mask, 'valor'].sum())

    return {
        'total': total,
        'por_emissor': por_emissor,
        'por_conglomerado': por_conglomerado,
        'por_setor': por_setor,
        'por_ativo': por_ativo,
        'pct_unsecured': valor_unsec / total,
        'valor_unsecured': valor_unsec,
        'pct_rating_baixo': valor_rat_baixo / total,
        'n_emissores': df['emissor'].nunique(),
        'n_ativos': len(df),
    }


def verificar_limites(met: dict) -> list[dict]:
    alertas: list[dict] = []

    def _add(tipo, valor, limite, formato='pct'):
        status, _ = classificar(valor, limite)
        if status == 'OK':
            return
        alertas.append({
            'tipo': tipo, 'valor': valor, 'limite': limite,
            'status': status,
            'excesso': max(0, valor - limite) if formato == 'pct' else (limite - valor),
            'formato': formato,
        })

    for emissor, p in met['por_emissor'].items():
        _add(f'Emissor: {emissor}', p, LIMITES['max_por_emissor'])
    for cong, p in met['por_conglomerado'].items():
        _add(f'Conglomerado: {cong}', p, LIMITES['max_por_conglomerado'])
    for setor, p in met['por_setor'].items():
        _add(f'Setor: {setor}', p, LIMITES['max_por_setor'])
    for ativo, p in met['por_ativo'].items():
        _add(f'Ativo: {ativo}', p, LIMITES['max_por_ativo'])

    _add('Exposição unsecured', met['pct_unsecured'], LIMITES['max_unsecured'])
    _add('Rating baixo (≤ BB)', met['pct_rating_baixo'], LIMITES['max_rating_baixo'])
    _add('Diversificação de emissores', met['n_emissores'], LIMITES['min_emissores'], formato='int')

    return alertas


# ═══════════════════════ DASHBOARD CONSOLE ═══════════════════════
def imprimir_dashboard(df: pd.DataFrame, met: dict, alertas: list[dict]) -> None:
    print("=" * 72)
    print("  PAINEL DE RISCO – RENDA FIXA PRIVADA")
    print("=" * 72)
    print(f"  Patrimônio total ....: R$ {met['total']:,.2f}")
    print(f"  Nº ativos ...........: {met['n_ativos']}")
    print(f"  Nº emissores ........: {met['n_emissores']}")

    def _tabela(titulo, series, limite):
        print(f"\n── {titulo} (limite {limite*100:.0f}%) ──")
        for nome, p in series.items():
            status, _ = classificar(p, limite)
            barra = '█' * int(p * 50)
            print(f"  [{status:<8}] {nome:<25} {p*100:6.2f}%  {barra}")

    _tabela('Por Emissor',      met['por_emissor'],      LIMITES['max_por_emissor'])
    _tabela('Por Conglomerado', met['por_conglomerado'], LIMITES['max_por_conglomerado'])
    _tabela('Por Setor',        met['por_setor'],        LIMITES['max_por_setor'])

    st, _ = classificar(met['pct_unsecured'], LIMITES['max_unsecured'])
    print(f"\n── Exposição Unsecured (limite {LIMITES['max_unsecured']*100:.0f}%) ──")
    print(f"  [{st}] {met['pct_unsecured']*100:.2f}%  (R$ {met['valor_unsecured']:,.2f})")

    st, _ = classificar(met['pct_rating_baixo'], LIMITES['max_rating_baixo'])
    print(f"\n── Rating baixo ≤ BB (limite {LIMITES['max_rating_baixo']*100:.0f}%) ──")
    print(f"  [{st}] {met['pct_rating_baixo']*100:.2f}%")

    print("\n── ALERTAS ──")
    if not alertas:
        print("  ✅ Nenhum limite violado. Carteira equilibrada.")
    else:
        for a in alertas:
            icone = '🚨' if a['status'] == 'CRÍTICO' else '⚠️ '
            if a['formato'] == 'pct':
                print(f"  {icone} [{a['status']}] {a['tipo']} → "
                      f"{a['valor']*100:.2f}% (limite {a['limite']*100:.2f}%)")
            else:
                print(f"  {icone} [{a['status']}] {a['tipo']} → "
                      f"{a['valor']} (mínimo {a['limite']})")
    print("=" * 72)


# ═══════════════════════ SIMULADOR DE APORTE ═══════════════════════
def simular_aporte(df, emissor, valor_aporte,
                   conglomerado=None, setor=None,
                   garantia=None, rating=None):
    base = df[df['emissor'] == emissor]
    if not base.empty:
        r = base.iloc[0]
        conglomerado = conglomerado or r['conglomerado']
        setor        = setor        or r['setor']
        garantia     = garantia     or r['garantia']
        rating       = rating       or r['rating']
    else:
        conglomerado = conglomerado or emissor
        setor        = setor        or 'Não Classificado'
        garantia     = garantia     or 'Quirografária'
        rating       = rating       or 'N/D'

    novo = pd.DataFrame([{
        'ativo': f'APORTE_{emissor}', 'emissor': emissor,
        'conglomerado': conglomerado, 'setor': setor,
        'garantia': garantia, 'rating': rating,
        'valor': valor_aporte, 'vencimento': '-', 'taxa': 0.0,
    }])
    df_novo = pd.concat([df, novo], ignore_index=True)

    antes  = calcular_metricas(df)
    depois = calcular_metricas(df_novo)
    alertas = verificar_limites(depois)

    pct_em_antes  = float(antes['por_emissor'].get(emissor, 0))
    pct_em_depois = float(depois['por_emissor'].get(emissor, 0))
    st_em, _      = classificar(pct_em_depois, LIMITES['max_por_emissor'])

    pct_setor_depois = float(depois['por_setor'].get(setor, 0))
    st_setor, _      = classificar(pct_setor_depois, LIMITES['max_por_setor'])

    print("\n" + "─" * 72)
    print("  SIMULAÇÃO DE APORTE")
    print("─" * 72)
    print(f"  Emissor ......: {emissor}")
    print(f"  Conglomerado .: {conglomerado}")
    print(f"  Setor ........: {setor}")
    print(f"  Garantia .....: {garantia}")
    print(f"  Valor ........: R$ {valor_aporte:,.2f}")
    print(f"  Patrimônio ...: R$ {antes['total']:,.2f} → R$ {depois['total']:,.2f}")
    print(f"  Exposição {emissor:<15}: {pct_em_antes*100:5.2f}% → "
          f"{pct_em_depois*100:5.2f}%  [{st_em}]")
    print(f"  Exposição setor {setor:<12}: {pct_setor_depois*100:5.2f}%  [{st_setor}]")

    atual_emissor = float(df.loc[df['emissor'] == emissor, 'valor'].sum())
    lim = LIMITES['max_por_emissor']
    x_max = (lim * antes['total'] - atual_emissor) / (1 - lim)
    if x_max > 0:
        print(f"\n  💡 Aporte máximo p/ manter {emissor} ≤ {lim*100:.0f}%: "
              f"R$ {x_max:,.2f}")
    else:
        print(f"\n  ⚠️  {emissor} já excede o limite. Considere reduzir antes de aportar.")

    if alertas:
        print(f"\n  ⚠️  {len(alertas)} alerta(s) após o aporte:")
        for a in alertas:
            icone = '🚨' if a['status'] == 'CRÍTICO' else '⚠️ '
            if a['formato'] == 'pct':
                print(f"    {icone} {a['tipo']} → {a['valor']*100:.2f}% "
                      f"(limite {a['limite']*100:.2f}%)")
            else:
                print(f"    {icone} {a['tipo']} → {a['valor']} "
                      f"(mínimo {a['limite']})")
    else:
        print("\n  ✅ Aporte seguro: todos os limites preservados.")
    print("─" * 72)

    return df_novo, depois, alertas


# ═══════════════════════ DASHBOARD EXCEL ═══════════════════════
def _aba_ranking(wb, nome_sheet, titulo, series, valores, limite):
    ws = wb.create_sheet(nome_sheet)
    ws['A1'] = titulo.upper()
    ws['A1'].font = Font(bold=True, size=13, color='1F4E78')

    headers = [titulo, 'Valor (R$)', 'Percentual', 'Limite', 'Status']
    header_fill = PatternFill('solid', fgColor='1F4E78')
    header_font = Font(bold=True, color='FFFFFF')
    thin = Side(style='thin', color='DDDDDD')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for j, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=j, value=h)
        c.font, c.fill, c.border = header_font, header_fill, border
        c.alignment = Alignment(horizontal='center')

    for i, (nome, p) in enumerate(series.items(), start=4):
        status, cor = classificar(p, limite)
        ws.cell(row=i, column=1, value=nome)
        ws.cell(row=i, column=2, value=float(valores.get(nome, 0))).number_format = '#,##0.00'
        ws.cell(row=i, column=3, value=float(p)).number_format = '0.00%'
        ws.cell(row=i, column=4, value=limite).number_format = '0.00%'
        ws.cell(row=i, column=5, value=status)
        for j in range(1, 6):
            c = ws.cell(row=i, column=j)
            c.border = border
        ws.cell(row=i, column=5).fill = PatternFill('solid', fgColor=cor)
        ws.cell(row=i, column=5).font = Font(bold=True)

    for j, w in enumerate([28, 18, 12, 10, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'


def gerar_dashboard_excel(df, met, alertas, caminho='dashboard_risco.xlsx'):
    wb = Workbook()
    header_fill = PatternFill('solid', fgColor='1F4E78')
    header_font = Font(bold=True, color='FFFFFF')
    thin = Side(style='thin', color='DDDDDD')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws = wb.active
    ws.title = 'Resumo'
    ws['A1'] = 'PAINEL DE RISCO – RENDA FIXA PRIVADA'
    ws['A1'].font = Font(bold=True, size=14, color='1F4E78')
    ws.merge_cells('A1:B1')

    linhas = [
        ('Patrimônio Total (R$)', met['total'], '#,##0.00'),
        ('Nº de Ativos',          met['n_ativos'], '0'),
        ('Nº de Emissores',       met['n_emissores'], '0'),
        ('Exposição Unsecured',   met['pct_unsecured'], '0.00%'),
        ('Rating ≤ BB',           met['pct_rating_baixo'], '0.00%'),
    ]
    for i, (rot, val, fmt) in enumerate(linhas, start=3):
        ws.cell(row=i, column=1, value=rot).font = Font(bold=True)
        c = ws.cell(row=i, column=2, value=val)
        c.number_format = fmt
        c.alignment = Alignment(horizontal='right')
    ws.column_dimensions['A'].width = 26
    ws.column_dimensions['B'].width = 20

    _aba_ranking(wb, 'Por Emissor', 'Por Emissor',
                 met['por_emissor'], df.groupby('emissor')['valor'].sum(),
                 LIMITES['max_por_emissor'])
    _aba_ranking(wb, 'Por Conglomerado', 'Por Conglomerado',
                 met['por_conglomerado'], df.groupby('conglomerado')['valor'].sum(),
                 LIMITES['max_por_conglomerado'])
    _aba_ranking(wb, 'Por Setor', 'Por Setor',
                 met['por_setor'], df.groupby('setor')['valor'].sum(),
                 LIMITES['max_por_setor'])

    ws = wb.create_sheet('Alertas')
    ws['A1'] = 'ALERTAS DE LIMITE'
    ws['A1'].font = Font(bold=True, size=13, color='C00000')
    headers = ['Status', 'Item', 'Valor Atual', 'Limite', 'Excesso']
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=j, value=h)
        c.font, c.fill, c.border = header_font, header_fill, border
        c.alignment = Alignment(horizontal='center')

    if not alertas:
        ws.cell(row=4, column=1, value='OK').fill = PatternFill('solid', fgColor='C6EFCE')
        ws.cell(row=4, column=2, value='Nenhum limite violado')
    else:
        for i, a in enumerate(alertas, start=4):
            _, cor = classificar(a['valor'] if a['formato'] == 'pct' else 0,
                                 a['limite'] if a['formato'] == 'pct' else 1)
            ws.cell(row=i, column=1, value=a['status'])
            ws.cell(row=i, column=2, value=a['tipo'])
            if a['formato'] == 'pct':
                ws.cell(row=i, column=3, value=float(a['valor'])).number_format = '0.00%'
                ws.cell(row=i, column=4, value=float(a['limite'])).number_format = '0.00%'
                ws.cell(row=i, column=5, value=float(a['excesso'])).number_format = '0.00%'
            else:
                ws.cell(row=i, column=3, value=a['valor'])
                ws.cell(row=i, column=4, value=a['limite'])
                ws.cell(row=i, column=5, value=a['excesso'])
            for j in range(1, 6):
                ws.cell(row=i, column=j).border = border
            ws.cell(row=i, column=1).fill = PatternFill('solid', fgColor=cor)
            ws.cell(row=i, column=1).font = Font(bold=True)
    for j, w in enumerate([12, 38, 14, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

    wb.save(caminho)
    print(f"\n📊 Dashboard gerado: {caminho}")


# ═══════════════════════ ENTRADA INTERATIVA ═══════════════════════
def consultar_ativo(codigo: str) -> Optional[dict]:
    return CATALOGO_ATIVOS.get(codigo)


def coletar_dados_manuais(codigo: str) -> dict:
    print(f"\n  Código '{codigo}' não encontrado no catálogo.")
    print("  Informe os dados do ativo manualmente:")
    emissor      = input("    Emissor ............: ").strip() or codigo
    conglomerado = input(f"    Conglomerado [{emissor}]: ").strip() or emissor
    setor        = input("    Setor (ex: Energia) : ").strip() or 'Não Classificado'
    garantia     = input("    Garantia [Quirografária/Real]: ").strip() or 'Quirografária'
    rating       = input("    Rating (ex: AAA) ...: ").strip().upper() or 'N/D'
    vencimento   = input("    Vencimento (AAAA-MM-DD) [opcional]: ").strip() or '-'
    taxa_txt     = input("    Taxa (% a.a.) [opcional]: ").strip()
    taxa = float(taxa_txt.replace(',', '.')) / 100 if taxa_txt else 0.0
    return {
        'emissor': emissor, 'conglomerado': conglomerado, 'setor': setor,
        'garantia': garantia, 'rating': rating,
        'vencimento': vencimento, 'taxa': taxa,
    }


def perguntar_ativo() -> Optional[dict]:
    while True:
        codigo = input("\n📌 Código do ativo (ex: PETR25) [ENTER p/ finalizar]: ").strip().upper()
        if not codigo:
            return None

        info = consultar_ativo(codigo)
        if info:
            print(f"  ✔ Encontrado: {info['emissor']} | {info['setor']} | "
                  f"rating {info['rating']} | garantia {info['garantia']}")
            if input("  Confirmar? [S/n]: ").strip().lower() == 'n':
                continue
        else:
            info = coletar_dados_manuais(codigo)

        while True:
            try:
                valor = parse_valor(input(f"  Valor aplicado em {codigo} (R$): "))
                if valor <= 0:
                    print("  ⚠ Valor deve ser positivo.")
                    continue
                break
            except ValueError:
                print("  ⚠ Valor inválido. Ex: 50000 ou 50.000,00")

        return {'ativo': codigo, **info, 'valor': valor}


def montar_carteira_interativa() -> pd.DataFrame:
    print("\n" + "=" * 72)
    print("  MONTAGEM INTERATIVA DA CARTEIRA")
    print("  Digite o código de cada ativo. ENTER vazio finaliza.")
    print(f"  ({len(CATALOGO_ATIVOS)} códigos disponíveis no catálogo)")
    print("=" * 72)

    ativos: list[dict] = []
    while True:
        item = perguntar_ativo()
        if item is None:
            break
        existente = next((a for a in ativos if a['ativo'] == item['ativo']), None)
        if existente:
            existente['valor'] += item['valor']
            print(f"  ➕ Posição consolidada em {item['ativo']}: "
                  f"R$ {existente['valor']:,.2f}")
        else:
            ativos.append(item)
        print(f"  Total parcial: {len(ativos)} ativo(s) | "
              f"R$ {sum(a['valor'] for a in ativos):,.2f}")

    if not ativos:
        print("\n⚠ Nenhum ativo informado – usando carteira de exemplo.")
        return CARTEIRA_SAMPLE.copy()

    return pd.DataFrame(ativos)


def simular_aporte_interativo(df: pd.DataFrame) -> None:
    while True:
        codigo = input("\n💡 Simular aporte em qual código? [ENTER p/ sair]: ").strip().upper()
        if not codigo:
            return
        info = consultar_ativo(codigo) or coletar_dados_manuais(codigo)
        try:
            valor = parse_valor(input(f"   Valor a aportar em {codigo} (R$): "))
        except ValueError:
            print("  ⚠ Valor inválido.")
            continue
        simular_aporte(
            df, emissor=info['emissor'], valor_aporte=valor,
            conglomerado=info['conglomerado'], setor=info['setor'],
            garantia=info['garantia'], rating=info['rating'],
        )


# ═══════════════════════ MAIN ═══════════════════════
def main():
    print("\n╔══════════════════════════════════════════════════════════╗")
    print("║   GESTOR DE RISCO – RENDA FIXA PRIVADA                  ║")
    print("╚══════════════════════════════════════════════════════════╝")
    print("  Como deseja carregar a carteira?")
    print("    [1] Digitar os códigos dos ativos (interativo)")
    print("    [2] Carregar de arquivo Excel")
    print("    [3] Usar carteira de exemplo")

    opcao = input("\n  Opção [1/2/3]: ").strip() or '1'

    if opcao == '1':
        df = montar_carteira_interativa()
    elif opcao == '2':
        caminho = input("  Caminho do arquivo .xlsx: ").strip()
        df = carregar_carteira(caminho)
    else:
        df = CARTEIRA_SAMPLE.copy()
        print("ℹ Usando carteira de exemplo.\n")

    met = calcular_metricas(df)
    alertas = verificar_limites(met)
    imprimir_dashboard(df, met, alertas)
    gerar_dashboard_excel(df, met, alertas, 'dashboard_risco.xlsx')

    if input("\n  Simular um aporte antes de executar? [s/N]: ").strip().lower() == 's':
        simular_aporte_interativo(df)


if __name__ == '__main__':
    main()
