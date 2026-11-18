import streamlit as st
import pandas as pd
import openpyxl
from docxtpl import DocxTemplate
from datetime import datetime, date
import json
import os
import io

st.set_page_config(
    page_title="Revisão GD - Apuração Fio B & Módulo de Inspeção",
    page_icon="⚡",
    layout="wide"
)

# -----------------------------------------------------------------------------
# CONSTANTES E USINAS ALVO
# -----------------------------------------------------------------------------
USINAS_ALVO = [
    "00395755601232",
    "00019403701254",
    "00393572001250",
    "00427341801294"
]

MESES_NOMES = [
    ("01", "01 - Janeiro"), ("02", "02 - Fevereiro"), ("03", "03 - Março"),
    ("04", "04 - Abril"),   ("05", "05 - Maio"),      ("06", "06 - Junho"),
    ("07", "07 - Julho"),   ("08", "08 - Agosto"),    ("09", "09 - Setembro"),
    ("10", "10 - Outubro"), ("11", "11 - Novembro"),  ("12", "12 - Dezembro")
]

# -----------------------------------------------------------------------------
# FUNÇÕES AUXILIARES DE FORMATAÇÃO E EXCEL
# -----------------------------------------------------------------------------
def escrever_celula(ws, cell_coord, value):
    cell = ws[cell_coord]
    if type(cell).__name__ == 'MergedCell':
        for range_ in ws.merged_cells.ranges:
            if cell_coord in range_:
                top_left = ws.cell(row=range_.min_row, column=range_.min_col)
                top_left.value = value
                return
    else:
        cell.value = value

def buscar_linha_por_texto(ws, col_num, texto_busca):
    texto_kw = texto_busca.strip().upper()
    for r in range(1, ws.max_row + 1):
        val = str(ws.cell(row=r, column=col_num).value or '').strip().upper()
        if texto_kw in val:
            return r
    return None

def buscar_linha_exata(ws, col_num, texto_busca):
    texto_kw = texto_busca.strip().upper()
    for r in range(1, ws.max_row + 1):
        val = str(ws.cell(row=r, column=col_num).value or '').strip().upper()
        if val == texto_kw:
            return r
    return None

def formatar_moeda_br(valor):
    return f"R$ {valor:,.2f}".replace('.', 'X').replace(',', '.').replace('X', ',')

def formatar_data_br(dt_obj):
    if pd.isna(dt_obj) or dt_obj is None:
        return ""
    if isinstance(dt_obj, (datetime, date)):
        return dt_obj.strftime("%d/%m/%Y")
    try:
        return pd.to_datetime(dt_obj).strftime("%d/%m/%Y")
    except Exception:
        return str(dt_obj)

def limpar_uc(valor):
    if pd.isna(valor):
        return ""
    return str(valor).strip().replace("'", "").replace('"', '').lstrip('0')

def converter_para_float(val):
    if pd.isna(val):
        return 0.0
    s = str(val).strip().replace(',', '.')
    try:
        return float(s)
    except Exception:
        return 0.0

@st.cache_data
def carregar_depara():
    mapa_nova_para_antiga = {}
    mapa_antiga_para_nova = {}
    if os.path.exists("depara_ucs.parquet"):
        try:
            df_dep = pd.read_parquet("depara_ucs.parquet")
            col_ant = [c for c in df_dep.columns if 'ANTIGA' in c.upper()][0]
            col_new = [c for c in df_dep.columns if 'ANEEL' in c.upper() or 'NOVA' in c.upper()][0]
            for ant, new in zip(df_dep[col_ant], df_dep[col_new]):
                u_ant, u_new = limpar_uc(ant), limpar_uc(new)
                if u_ant and u_new:
                    mapa_antiga_para_nova[u_ant] = u_new
                    mapa_nova_para_antiga[u_new] = u_ant
        except Exception as e:
            st.warning(f"Aviso ao ler depara_ucs.parquet: {e}")
    return mapa_nova_para_antiga, mapa_antiga_para_nova

mapa_nova_para_antiga, mapa_antiga_para_nova = carregar_depara()

# -----------------------------------------------------------------------------
# CONFIGURAÇÕES ANUAIS DE TARIFAS E IMPOSTOS (PADRÃO VIGENTE 2026 = 1.145452)
# -----------------------------------------------------------------------------
ARQUIVO_CONFIGS = "configuracoes_anuais.json"

def criar_bandeiras_padrao():
    return {m_num: "Verde" for m_num, _ in MESES_NOMES}

CONFIGS_PADRAO = {
    "2023": {"PIS": 0.9398, "COFINS": 4.3455, "ICMS": 19.0000, "TARIFA": 1.145452, "BANDEIRAS": criar_bandeiras_padrao()},
    "2024": {"PIS": 0.9398, "COFINS": 4.3455, "ICMS": 19.0000, "TARIFA": 1.145452, "BANDEIRAS": criar_bandeiras_padrao()},
    "2025": {"PIS": 0.9398, "COFINS": 4.3455, "ICMS": 19.0000, "TARIFA": 1.145452, "BANDEIRAS": criar_bandeiras_padrao()},
    "2026": {"PIS": 0.9398, "COFINS": 4.3455, "ICMS": 19.0000, "TARIFA": 1.145452, "BANDEIRAS": criar_bandeiras_padrao()},
}

def carregar_configuracoes():
    if not os.path.exists(ARQUIVO_CONFIGS):
        with open(ARQUIVO_CONFIGS, "w", encoding="utf-8") as f:
            json.dump(CONFIGS_PADRAO, f, indent=4)
        return CONFIGS_PADRAO
    try:
        with open(ARQUIVO_CONFIGS, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return CONFIGS_PADRAO

if 'configs_anuais' not in st.session_state:
    st.session_state['configs_anuais'] = carregar_configuracoes()

configs_salvas = st.session_state['configs_anuais']

# -----------------------------------------------------------------------------
# BARRA LATERAL (SIDEBAR)
# -----------------------------------------------------------------------------
st.sidebar.header("⚙️ Tarifa Vigente & Impostos (2026)")

col_a, col_b = st.sidebar.columns(2)
with col_a:
    pis_input = st.sidebar.number_input("PIS (%)", value=float(configs_salvas.get("2026", {}).get("PIS", 0.9398)), step=0.0001, format="%.4f")
    cofins_input = st.sidebar.number_input("COFINS (%)", value=float(configs_salvas.get("2026", {}).get("COFINS", 4.3455)), step=0.0001, format="%.4f")
with col_b:
    icms_input = st.sidebar.number_input("ICMS (%)", value=float(configs_salvas.get("2026", {}).get("ICMS", 19.00)), step=0.0001, format="%.4f")
    tarifa_input_ano = st.sidebar.number_input("Tarifa Vigente (R$)", value=float(configs_salvas.get("2026", {}).get("TARIFA", 1.145452)), step=0.000001, format="%.6f")

if st.sidebar.button("💾 Salvar Tarifa Vigente"):
    tarifa_atualizada = round(float(tarifa_input_ano), 6)
    for ano in ["2023", "2024", "2025", "2026"]:
        if ano not in configs_salvas:
            configs_salvas[ano] = {}
        configs_salvas[ano]["PIS"] = pis_input
        configs_salvas[ano]["COFINS"] = cofins_input
        configs_salvas[ano]["ICMS"] = icms_input
        configs_salvas[ano]["TARIFA"] = tarifa_atualizada

    st.session_state['configs_anuais'] = configs_salvas
    with open(ARQUIVO_CONFIGS, "w", encoding="utf-8") as f:
        json.dump(configs_salvas, f, indent=4)
    st.sidebar.success("Tarifa vigente salva com sucesso para todos os cálculos!")

# -----------------------------------------------------------------------------
# TELA PRINCIPAL
# -----------------------------------------------------------------------------
st.title("⚡ Apuração de Fio B & Revisão de Anomalia GD")

st.subheader("1. Carregamento do Relatório Analítico de Eventos")
arquivo_eventos = st.file_uploader("Upload da Base Analítica (.xlsx / .xls):", type=["xlsx", "xls"])

st.divider()

if arquivo_eventos is not None:
    try:
        df_ev = pd.read_excel(arquivo_eventos)

        # Mapeamento e Tratamento de Colunas
        col_ref = 'REFERENCIA FATURA' if 'REFERENCIA FATURA' in df_ev.columns else ('COMPETENCY_DATE' if 'COMPETENCY_DATE' in df_ev.columns else 'INVOICING_PERIOD')
        df_ev['DT_REF'] = pd.to_datetime(df_ev[col_ref], errors='coerce')
        df_ev['CICLO_EV'] = df_ev['DT_REF'].dt.strftime('%m/%Y')
        
        df_ev['DT_LEITURA_ANT_DT'] = pd.to_datetime(df_ev['DT_LEITURA_ANTERIOR'], errors='coerce').dt.date
        df_ev['DT_LEITURA_ATU_DT'] = pd.to_datetime(df_ev['DT_LEITURA_ATUAL'], errors='coerce').dt.date

        df_ev['UC_BENEFICIARIA'] = df_ev['UC_IDENTIFIER'].apply(limpar_uc)
        df_ev['QTD_KWH'] = df_ev['QTD_EVENTO'].apply(converter_para_float)
        df_ev['VALOR_RS'] = df_ev['EVENTO_VALOR_R$'].apply(converter_para_float)

        # ---------------------------------------------------------------------
        # 2. SELEÇÃO DA GERADORA E PERÍODO DE LEITURA
        # ---------------------------------------------------------------------
        st.subheader("2. Mapeamento de Geradora & Período de Leitura")
        col_m1, col_m2, col_m3 = st.columns([1.5, 1, 1])

        with col_m1:
            uc_geradora_sel_bruta = st.selectbox("Selecione a Usina Geradora:", USINAS_ALVO)
            uc_geradora_nova = limpar_uc(uc_geradora_sel_bruta)
            uc_geradora_antiga = mapa_nova_para_antiga.get(uc_geradora_nova, "")
            
            st.caption(f"📌 **UC Nova:** `{uc_geradora_nova}` | **UC Antiga:** `{uc_geradora_antiga if uc_geradora_antiga else 'Não localizada no De-Para'}`")

        with col_m2:
            dt_inicio = st.date_input("Data Inicial do Período (Opcional):", value=None, format="DD/MM/YYYY")
        with col_m3:
            dt_fim = st.date_input("Data Final do Período (Opcional):", value=None, format="DD/MM/YYYY")

        # ---------------------------------------------------------------------
        # 3. FILTRAGEM DOS EVENTOS DE FIO B DA GERADORA ALVO
        # ---------------------------------------------------------------------
        df_filtrado_per = df_ev.copy()
        if dt_inicio is not None and dt_fim is not None:
            mask_periodo = (df_ev['DT_LEITURA_ATU_DT'] >= dt_inicio) & (df_ev['DT_LEITURA_ANT_DT'] <= dt_fim)
            df_filtrado_per = df_ev[mask_periodo].copy()
        elif dt_inicio is not None:
            df_filtrado_per = df_ev[df_ev['DT_LEITURA_ATU_DT'] >= dt_inicio].copy()
        elif dt_fim is not None:
            df_filtrado_per = df_ev[df_ev['DT_LEITURA_ANT_DT'] <= dt_fim].copy()

        desc_uppercase = df_filtrado_per['DESC_EVENTO'].astype(str).str.upper()
        
        mask_parc_injet = desc_uppercase.str.contains('PARC INJET S/DESC', na=False)
        mask_nova = desc_uppercase.str.contains(uc_geradora_nova, na=False)
        mask_antiga = desc_uppercase.str.contains(uc_geradora_antiga, na=False) if uc_geradora_antiga else pd.Series(False, index=df_filtrado_per.index)
        
        df_eventos_geradora = df_filtrado_per[mask_parc_injet & (mask_nova | mask_antiga)].copy()

        df_eventos_geradora = df_eventos_geradora.drop_duplicates(subset=['UC_BENEFICIARIA', 'COMPETENCY_DATE', 'DESC_EVENTO', 'QTD_KWH', 'VALOR_RS'])

        if not df_eventos_geradora.empty:
            def identificar_origem(desc):
                desc_s = str(desc).upper()
                if uc_geradora_nova in desc_s:
                    return "UC Nova"
                elif uc_geradora_antiga and uc_geradora_antiga in desc_s:
                    return f"UC Antiga ({uc_geradora_antiga})"
                return "Outro"

            df_eventos_geradora['ORIGEM_UC_GERADORA'] = df_eventos_geradora['DESC_EVENTO'].apply(identificar_origem)

            # -----------------------------------------------------------------
            # 4. SELEÇÃO DA BENEFICIÁRIA E DECLARAÇÃO DA INSPEÇÃO
            # -----------------------------------------------------------------
            lista_beneficiarias = sorted(df_eventos_geradora['UC_BENEFICIARIA'].unique().tolist())
            
            st.divider()
            st.subheader("3. Seleção de Beneficiária & Dados da Inspeção / TOI")
            col_b1, col_b2 = st.columns([1.5, 2])
            
            with col_b1:
                ben_selecionada = st.selectbox(
                    f"Beneficiárias encontradas ({len(lista_beneficiarias)} UCs):",
                    options=["TODAS AS BENEFICIÁRIAS"] + lista_beneficiarias
                )

            col_p1, col_p2, col_p3 = st.columns(3)
            with col_p1:
                num_inspecao = st.text_input("Nº da Inspeção / Termo / NS", value="", placeholder="Ex: 196126605")
                custos_administrativos = {
                    "MONOFASICO": 163.72,
                    "BIFASICO": 245.61,
                    "TRIFASICO": 409.41
                }
                if "fase_instalacao" not in st.session_state:
                    st.session_state["fase_instalacao"] = "BIFASICO"
                if "custo_adm" not in st.session_state:
                    st.session_state["custo_adm"] = custos_administrativos[st.session_state["fase_instalacao"]]

                def atualizar_custo_administrativo():
                    st.session_state["custo_adm"] = custos_administrativos[st.session_state["fase_instalacao"]]

                fase = st.selectbox(
                    "Fase da Instalação",
                    ["BIFASICO", "MONOFASICO", "TRIFASICO"],
                    key="fase_instalacao",
                    on_change=atualizar_custo_administrativo
                )
                data_inspecao_input = st.date_input("Data da Inspeção / TOI", value=None, format="DD/MM/YYYY")

            with col_p2:
                motivo_revisao = st.text_input("Motivo da Irregularidade", value="", placeholder="Ex: Procedimento Irregular")
                endereco_cliente = st.text_input("Endereço do Cliente", value="", placeholder="Ex: RUA EXEMPLO, 123")
                vencimento_carta = st.text_input("Vencimento da Carta", value="", placeholder="Ex: 29/09/2026")

            with col_p3:
                classe_consumo = st.text_input("Classe de Consumo", value="", placeholder="Ex: Residencial pleno")
                custo_adm = st.number_input("Custo Administrativo (R$)", key="custo_adm", format="%.2f")
                correcao_monetaria = st.number_input("Correção Monetária (R$)", value=0.0, format="%.2f")

            # -----------------------------------------------------------------
            # 5. CÁLCULO DE CICLOS
            # -----------------------------------------------------------------
            if ben_selecionada != "TODAS AS BENEFICIÁRIAS":
                df_exibicao = df_eventos_geradora[df_eventos_geradora['UC_BENEFICIARIA'] == ben_selecionada].copy()
            else:
                df_exibicao = df_eventos_geradora.copy()

            tarifa_vigente_unica = float(configs_salvas.get("2026", {}).get("TARIFA", 1.145452))

            ciclos_processados = []
            for (ciclo, uc_ben), group in df_exibicao.groupby(['CICLO_EV', 'UC_BENEFICIARIA']):
                dt_ini_c = group['DT_LEITURA_ANT_DT'].dropna().iloc[0] if not group['DT_LEITURA_ANT_DT'].dropna().empty else None
                dt_fim_c = group['DT_LEITURA_ATU_DT'].dropna().iloc[0] if not group['DT_LEITURA_ATU_DT'].dropna().empty else None
                dt_ref_c = group['DT_REF'].dropna().iloc[0]

                dias_totais_ciclo = (dt_fim_c - dt_ini_c).days if (dt_ini_c and dt_fim_c) else 30
                dias_totais_ciclo = max(dias_totais_ciclo, 1)

                if dt_inicio is not None and dt_fim is not None and dt_ini_c and dt_fim_c:
                    start_overlap = max(dt_ini_c, dt_inicio)
                    end_overlap = min(dt_fim_c, dt_fim)
                    dias_irregulares = (end_overlap - start_overlap).days
                    dias_irregulares = max(dias_irregulares, 0)
                else:
                    dias_irregulares = dias_totais_ciclo

                proporcao = min(max(dias_irregulares / dias_totais_ciclo, 0.0), 1.0)
                
                kwh_injetado = group['QTD_KWH'].sum()
                val_fio_b_integral = group['VALOR_RS'].sum()

                kwh_irreg = round(kwh_injetado * proporcao, 2)

                ano_ciclo = str(dt_ref_c.year) if pd.notna(dt_ref_c) else "2026"

                revisado_bruto = round(kwh_irreg * tarifa_vigente_unica, 2)
                diferenca_a_cobrar = round(revisado_bruto - val_fio_b_integral, 2)

                ciclos_processados.append({
                    'CICLO': ciclo,
                    'UC_BENEFICIARIA': uc_ben,
                    'ORIGEM_UC_GERADORA': group['ORIGEM_UC_GERADORA'].iloc[0],
                    'DT_REF': dt_ref_c,
                    'ANO_REF': ano_ciclo,
                    'DATA_INICIAL': formatar_data_br(dt_ini_c),
                    'DATA_FINAL': formatar_data_br(dt_fim_c),
                    'DIAS_CICLO': dias_totais_ciclo,
                    'DIAS_IRREG': dias_irregulares,
                    'PROPORCAO_PCT': f"{proporcao * 100:.1f}%",
                    'KWH_INJETADO': kwh_injetado,
                    'QUANTIDADE_FATURADO': kwh_irreg,
                    'VALOR_JA_FATURADO': val_fio_b_integral,
                    'VALOR_REVISADO_BRUTO': revisado_bruto,
                    'DIFERENCA_LIQUIDA': diferenca_a_cobrar,
                    'TARIFA_APLICADA': tarifa_vigente_unica
                })

            df_resultado = pd.DataFrame(ciclos_processados)

            st.divider()
            st.subheader(f"📊 Mapeamento do Fio B & Ciclos: **{ben_selecionada}**")

            st.data_editor(
                df_resultado[['CICLO', 'UC_BENEFICIARIA', 'ORIGEM_UC_GERADORA', 'DATA_INICIAL', 'DATA_FINAL', 'DIAS_CICLO', 'DIAS_IRREG', 'PROPORCAO_PCT', 'QUANTIDADE_FATURADO', 'VALOR_JA_FATURADO', 'VALOR_REVISADO_BRUTO', 'DIFERENCA_LIQUIDA']],
                column_config={
                    "CICLO": st.column_config.TextColumn("Ciclo", disabled=True),
                    "UC_BENEFICIARIA": st.column_config.TextColumn("UC Beneficiária", disabled=True),
                    "ORIGEM_UC_GERADORA": st.column_config.TextColumn("Identificação Usina", disabled=True),
                    "DATA_INICIAL": st.column_config.TextColumn("Início Ciclo", disabled=True),
                    "DATA_FINAL": st.column_config.TextColumn("Fim Ciclo", disabled=True),
                    "DIAS_CICLO": st.column_config.NumberColumn("Dias Ciclo", format="%d", disabled=True),
                    "DIAS_IRREG": st.column_config.NumberColumn("Dias Irreg.", format="%d", disabled=True),
                    "PROPORCAO_PCT": st.column_config.TextColumn("Proporção", disabled=True),
                    "QUANTIDADE_FATURADO": st.column_config.NumberColumn("Energia Injetada (kWh)", format="%.2f", disabled=True),
                    "VALOR_JA_FATURADO": st.column_config.NumberColumn("Valor Fio B Integral (R$)", format="R$ %.2f", disabled=True),
                    "VALOR_REVISADO_BRUTO": st.column_config.NumberColumn("Revisado Bruto (R$)", format="R$ %.2f", disabled=True),
                    "DIFERENCA_LIQUIDA": st.column_config.NumberColumn("Diferença A Cobrar (R$)", format="R$ %.2f", disabled=True)
                },
                hide_index=True,
                use_container_width=True
            )

            # -----------------------------------------------------------------
            # 6. TOTAIS ACUMULADOS DINÂMICOS (INCLUINDO CUSTO ADM E CORREÇÃO)
            # -----------------------------------------------------------------
            tot_ben_unicas = df_resultado['UC_BENEFICIARIA'].nunique()
            tot_kwh_periodo = df_resultado['QUANTIDADE_FATURADO'].sum()
            tot_fio_b_periodo = df_resultado['VALOR_JA_FATURADO'].sum()
            tot_revisado_periodo = df_resultado['VALOR_REVISADO_BRUTO'].sum()
            tot_diferenca_periodo = df_resultado['DIFERENCA_LIQUIDA'].sum()

            # Cálculo do Total Geral da Fatura (Diferença + Custo Adm + Correção)
            tot_fatura_final = tot_diferenca_periodo + custo_adm + correcao_monetaria

            st.divider()
            txt_periodo = f"de {formatar_data_br(dt_inicio)} a {formatar_data_br(dt_fim)}" if (dt_inicio and dt_fim) else "Todo o Histórico"
            st.markdown(f"### 📈 Totais Acumulados ({'UC ' + ben_selecionada if ben_selecionada != 'TODAS AS BENEFICIÁRIAS' else 'Todas as UCs'}) - Período: {txt_periodo}")
            
            m1, m2, m3, m4, m5 = st.columns(5)
            m1.metric("Total Energia Injetada", f"{tot_kwh_periodo:,.2f} kWh".replace(',', 'X').replace('.', ',').replace('X', '.'))
            m2.metric("Total Fio B Cobrado", f"R$ {tot_fio_b_periodo:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
            m3.metric("Energia x Tarifa atual", f"R$ {tot_revisado_periodo:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
            m4.metric("Diferença da Energia - Já Pago", f"R$ {tot_diferenca_periodo:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
            
            # Métrica com destaque para o valor total consolidado
            m5.metric("TOTAL DA FATURA + CUSTO ADM", f"R$ {tot_fatura_final:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))

            if custo_adm > 0 or correcao_monetaria > 0:
                diferenca_formatada = formatar_moeda_br(tot_diferenca_periodo).replace("$", "\\$")
                custo_adm_formatado = formatar_moeda_br(custo_adm).replace("$", "\\$")
                correcao_formatada = formatar_moeda_br(correcao_monetaria).replace("$", "\\$")
                st.caption(f"💡 **Nota:** O *Total da Fatura* inclui **{diferenca_formatada}** (Diferença de Tarifas) + **{custo_adm_formatado}** (Custo Adm) + **{correcao_formatada}** (Correção Monetária).")

            # -----------------------------------------------------------------
            # 7. GERAÇÃO DOS ARQUIVOS DE EXPORTAÇÃO (EXCEL / WORD)
            # -----------------------------------------------------------------
            st.divider()
            st.subheader("🚀 Gerar e Baixar Documentos do Processo")

            if st.button("📊 Processar e Gerar Planilha Excel + Notificação Word", type="primary"):
                nome_modelo_excel = 'PLANILHA DE MODELO.xlsx'
                if not os.path.exists(nome_modelo_excel):
                    nome_modelo_excel = 'PLANILHA DE CALCULO 286261501245 (1).xlsx'

                wb = openpyxl.load_workbook(nome_modelo_excel)
                ws = wb['Planilha1']

                cliente_nome = str(df_exibicao['CLIENTE'].dropna().iloc[0]).strip() if not df_exibicao['CLIENTE'].dropna().empty else "CLIENTE GD"

                num_ciclos = len(df_resultado)
                TEMPLATE_CYCLE_ROWS = 19
                delta = num_ciclos - TEMPLATE_CYCLE_ROWS

                if delta > 0:
                    ws.insert_rows(35, amount=delta)
                elif delta < 0:
                    ws.delete_rows(16 + num_ciclos, amount=abs(delta))

                # Preenchimento do Cabeçalho no Excel
                uc_relatorio = ben_selecionada if ben_selecionada != "TODAS AS BENEFICIÁRIAS" else uc_geradora_nova
                escrever_celula(ws, 'M3', num_inspecao if num_inspecao else "N/A")
                escrever_celula(ws, 'D7', uc_relatorio)
                escrever_celula(ws, 'G7', cliente_nome)
                escrever_celula(ws, 'D8', endereco_cliente if endereco_cliente else "N/A")
                escrever_celula(ws, 'E9', classe_consumo if classe_consumo else "Residencial")
                escrever_celula(ws, 'K9', fase)
                escrever_celula(ws, 'E11', motivo_revisao if motivo_revisao else "Procedimento Irregular")

                dt_ini_str = formatar_data_br(dt_inicio) if dt_inicio else "Início do histórico"
                dt_fim_str = formatar_data_br(dt_fim) if dt_fim else "Fim do histórico"
                escrever_celula(ws, 'D12', f"{dt_ini_str} a {dt_fim_str}")
                escrever_celula(ws, 'K12', str(num_ciclos))

                # Preenchimento das Linhas de Ciclo
                linha_atual = 16
                total_kwh_excel = 0.0
                total_fio_b_excel = 0.0
                total_dif_excel = 0.0

                for _, row in df_resultado.sort_values('DT_REF').iterrows():
                    kwh_irreg = row['QUANTIDADE_FATURADO']
                    val_fio = row['VALOR_JA_FATURADO']
                    dif_liq = row['DIFERENCA_LIQUIDA']

                    total_kwh_excel += kwh_irreg
                    total_fio_b_excel += val_fio
                    total_dif_excel += dif_liq

                    escrever_celula(ws, f'B{linha_atual}', row['CICLO'])
                    escrever_celula(ws, f'C{linha_atual}', "Compensação créditos / Fio B")
                    escrever_celula(ws, f'E{linha_atual}', row['DATA_INICIAL'])
                    escrever_celula(ws, f'F{linha_atual}', row['DATA_FINAL'])
                    escrever_celula(ws, f'G{linha_atual}', row['DIAS_IRREG'])
                    escrever_celula(ws, f'H{linha_atual}', row['DIAS_CICLO'])
                    escrever_celula(ws, f'I{linha_atual}', kwh_irreg)
                    escrever_celula(ws, f'J{linha_atual}', 0)
                    escrever_celula(ws, f'K{linha_atual}', f"=I{linha_atual}-J{linha_atual}")
                    
                    # Plotagem de 1.145452 com 6 casas decimais na Coluna L
                    escrever_celula(ws, f'L{linha_atual}', round(tarifa_vigente_unica, 6))
                    ws[f'L{linha_atual}'].number_format = '0.000000'

                    escrever_celula(ws, f'M{linha_atual}', val_fio)
                    escrever_celula(ws, f'N{linha_atual}', dif_liq)

                    linha_atual += 1

                # -------------------------------------------------------------
                # PREENCHIMENTO DINÂMICO DE F36 (COMPENSAÇÃO) E F37 (TOTAL FIO B)
                # -------------------------------------------------------------
                r_comp = buscar_linha_por_texto(ws, 2, "COMPENSAÇÃO") or (36 + delta)
                r_fiob = buscar_linha_por_texto(ws, 2, "FIO B COBRADO") or (37 + delta)

                escrever_celula(ws, f'F{r_comp}', round(total_kwh_excel, 2))
                escrever_celula(ws, f'F{r_fiob}', formatar_moeda_br(total_fio_b_excel))

                # -------------------------------------------------------------
                # FECHAMENTO TRIBUTÁRIO (RODAPÉ)
                # -------------------------------------------------------------
                config_2026 = configs_salvas.get("2026", {})

                aliquota_pis = config_2026.get("PIS", 0.9398)
                aliquota_cofins = config_2026.get("COFINS", 4.3455)
                aliquota_icms = config_2026.get("ICMS", 19.00)

                valor_pis = round(total_dif_excel * (aliquota_pis / 100), 2)
                valor_cofins = round(total_dif_excel * (aliquota_cofins / 100), 2)
                valor_icms = round(total_dif_excel * (aliquota_icms / 100), 2)
                valor_total_fatura = round(total_dif_excel + custo_adm + correcao_monetaria, 2)

                # Busca exata do item 'CONSUMO' na Coluna B para não confundir com 'Classe de consumo' na C9
                r_consumo = buscar_linha_exata(ws, 2, "CONSUMO") or (43 + delta)
                r_cofins = buscar_linha_por_texto(ws, 2, "VALOR DO COFINS") or (44 + delta)
                r_custo = buscar_linha_por_texto(ws, 2, "CUSTO ADMINISTRATIVO") or (45 + delta)
                r_correcao = buscar_linha_por_texto(ws, 2, "CORREÇÃO MONETÁRIA") or (46 + delta)

                r_pis = buscar_linha_por_texto(ws, 8, "VALOR DO PIS") or (43 + delta)
                r_icms = buscar_linha_por_texto(ws, 8, "VALOR DO ICMS") or (44 + delta)
                r_total = buscar_linha_por_texto(ws, 8, "TOTAL DA FATURA") or (49 + delta)

                escrever_celula(ws, f'F{r_consumo}', formatar_moeda_br(total_dif_excel))
                escrever_celula(ws, f'F{r_cofins}', formatar_moeda_br(valor_cofins))
                escrever_celula(ws, f'F{r_custo}', formatar_moeda_br(custo_adm))
                escrever_celula(ws, f'F{r_correcao}', formatar_moeda_br(correcao_monetaria))

                escrever_celula(ws, f'L{r_pis}', formatar_moeda_br(valor_pis))
                escrever_celula(ws, f'L{r_icms}', formatar_moeda_br(valor_icms))
                escrever_celula(ws, f'L{r_total}', formatar_moeda_br(valor_total_fatura))

                excel_buffer = io.BytesIO()
                wb.save(excel_buffer)
                excel_buffer.seek(0)

                # Preenchimento da Carta Notificação Word
                nome_modelo_word = 'CARTA_MODELO.docx'
                if os.path.exists(nome_modelo_word):
                    doc = DocxTemplate(nome_modelo_word)
                    contexto_word = {
                        'uc_geradora': uc_geradora_nova,
                        'num_inspecao': num_inspecao if num_inspecao else "N/A",
                        'cliente': cliente_nome,
                        'uc': uc_relatorio,
                        'endereco': endereco_cliente if endereco_cliente else "N/A",
                        'vencimento': vencimento_carta if vencimento_carta else "N/A",
                        'data_inspecao': formatar_data_br(data_inspecao_input),
                        'consumo_kwh': f"{total_kwh_excel:,.0f}".replace(',', '.'),
                        'valor_total': formatar_moeda_br(valor_total_fatura),
                        'periodo_inicio': dt_ini_str,
                        'periodo_fim': dt_fim_str,
                        'dias_anomalia': str(num_ciclos * 30)
                    }
                    doc.render(contexto_word)
                    word_buffer = io.BytesIO()
                    doc.save(word_buffer)
                    word_buffer.seek(0)
                else:
                    word_buffer = None

                st.session_state['pronto_download'] = True
                st.session_state['excel_fio_b'] = excel_buffer.getvalue()
                st.session_state['word_fio_b'] = word_buffer.getvalue() if word_buffer else None
                st.session_state['uc_alvo_nome'] = uc_relatorio
                st.rerun()

            if st.session_state.get('pronto_download', False):
                uc_ben = st.session_state.get('uc_alvo_nome', 'RELATORIO')
                st.success("✅ Arquivos e memórias de cálculo gerados com sucesso!")

                col_dl1, col_dl2 = st.columns(2)
                with col_dl1:
                    st.download_button(
                        label="📥 Baixar Planilha Excel (.xlsx)",
                        data=st.session_state['excel_fio_b'],
                        file_name=f"FIO_B_REVISAO_UC_{uc_ben}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )

                if st.session_state.get('word_fio_b'):
                    with col_dl2:
                        st.download_button(
                            label="📥 Baixar Notificação Word (.docx)",
                            data=st.session_state['word_fio_b'],
                            file_name=f"NOTIFICACAO_FIO_B_UC_{uc_ben}.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        )

        else:
            st.warning("Nenhum evento do tipo 'PARC INJET S/DESC' foi localizado para esta usina no período informado.")

    except Exception as e:
        st.error(f"Erro ao processar o relatório analítico: {e}")