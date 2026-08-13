import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter
import re
from docxtpl import DocxTemplate
from datetime import datetime
import json
import os
import io

st.set_page_config(
    page_title="Revisão de Faturamento",
    page_icon="⚡",
    layout="wide"
)

# -----------------------------------------------------------------------------
# FUNÇÕES AUXILIARES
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

def calcular_dias(dt_ini_str, dt_fim_str):
    try:
        d1 = datetime.strptime(str(dt_ini_str).strip(), "%d/%m/%Y")
        d2 = datetime.strptime(str(dt_fim_str).strip(), "%d/%m/%Y")
        return (d2 - d1).days
    except Exception:
        return None

def formatar_moeda_br(valor):
    return f"R$ {valor:,.2f}".replace('.', 'X').replace(',', '.').replace('X', ',')

# -----------------------------------------------------------------------------
# 1. GERENCIAMENTO DE ALÍQUOTAS E TARIFAS POR ANO (Salvas em JSON)
# -----------------------------------------------------------------------------
ARQUIVO_CONFIGS = "configuracoes_anuais.json"

CONFIGS_PADRAO = {
    "2023": {"PIS": 0.9398, "COFINS": 4.3455, "ICMS": 19.0000, "TARIFA": 0.600000},
    "2024": {"PIS": 0.9398, "COFINS": 4.3455, "ICMS": 19.0000, "TARIFA": 0.620000},
    "2025": {"PIS": 0.9398, "COFINS": 4.3455, "ICMS": 19.0000, "TARIFA": 0.849400},
    "2026": {"PIS": 0.9398, "COFINS": 4.3455, "ICMS": 19.0000, "TARIFA": 0.891810},
}

if not os.path.exists(ARQUIVO_CONFIGS):
    with open(ARQUIVO_CONFIGS, "w", encoding="utf-8") as f:
        json.dump(CONFIGS_PADRAO, f, indent=4)

with open(ARQUIVO_CONFIGS, "r", encoding="utf-8") as f:
    configs_salvas = json.load(f)

# -----------------------------------------------------------------------------
# 2. BARRA LATERAL (SIDEBAR) - CONFIGURAÇÃO DE ALÍQUOTAS E TARIFAS
# -----------------------------------------------------------------------------
st.sidebar.header("⚙️ Configurações Anuais (Alíquotas e Tarifas)")
st.sidebar.info("Ajuste as alíquotas (4 casas) e tarifas por ano. Elas ficarão salvas.")

ano_selecionado = st.sidebar.selectbox("Selecione o Ano para Configurar:", ["2023", "2024", "2025", "2026"])

col_a, col_b = st.sidebar.columns(2)
with col_a:
    pis_input = st.sidebar.number_input("PIS (%)", value=float(configs_salvas[ano_selecionado].get("PIS", 0.9398)), step=0.0001, format="%.4f")
    cofins_input = st.sidebar.number_input("COFINS (%)", value=float(configs_salvas[ano_selecionado].get("COFINS", 4.3455)), step=0.0001, format="%.4f")
with col_b:
    icms_input = st.sidebar.number_input("ICMS (%)", value=float(configs_salvas[ano_selecionado].get("ICMS", 19.00)), step=0.0001, format="%.4f")
    tarifa_input_ano = st.sidebar.number_input("Tarifa Vigente (R$)", value=float(configs_salvas[ano_selecionado].get("TARIFA", 0.849400)), step=0.000001, format="%.6f")

if st.sidebar.button("💾 Salvar Configurações"):
    configs_salvas[ano_selecionado] = {
        "PIS": pis_input,
        "COFINS": cofins_input,
        "ICMS": icms_input,
        "TARIFA": tarifa_input_ano
    }
    with open(ARQUIVO_CONFIGS, "w", encoding="utf-8") as f:
        json.dump(configs_salvas, f, indent=4)
    st.sidebar.success(f"Configurações de {ano_selecionado} salvas com sucesso!")

# -----------------------------------------------------------------------------
# 3. INTERFACE PRINCIPAL - BLOCOS 1 E 2
# -----------------------------------------------------------------------------
st.title("⚡ Gerador de Planilha de Cálculo & Notificação Word")

col_upload1, col_upload2, col_dados = st.columns([1, 1, 1.2])

with col_upload1:
    st.subheader("1. Histórico de Consumo (Extraído no Sharepoint)")
    arquivo_csv = st.file_uploader("Selecione o CSV (HC_UC...)", type=["csv"])

with col_upload2:
    st.subheader("2. Dados Beneficiárias (Informações Fornecidas por E-mail)")
    arquivo_excel2 = st.file_uploader("Selecione o Excel (ASSOCIACAO...)", type=["xlsx", "xls"])

val_uc_geradora = "39051201230"
if arquivo_excel2 is not None:
    try:
        xls_temp = pd.ExcelFile(arquivo_excel2)
        aba_temp = [s for s in xls_temp.sheet_names if 'ASSOCIACAO' in s or 'Planilha' in s]
        nome_aba_temp = aba_temp[0] if aba_temp else xls_temp.sheet_names[0]
        df_temp = pd.read_excel(arquivo_excel2, sheet_name=nome_aba_temp)
        if 'UC_GERADORA' in df_temp.columns:
            val_uc_geradora = str(df_temp['UC_GERADORA'].dropna().iloc[0]).strip()
    except Exception:
        pass

with col_dados:
    st.subheader("3. Dados da Unidade Consumidora (UC) e Inspeção")
    uc_geradora_input = st.text_input("Nº da Unidade Consumidora GERADORA", value=val_uc_geradora)
    num_inspecao = st.text_input("Nº da Inspeção / NS", value="INSIRA SEU VALOR")
    motivo_revisao = st.text_input("Motivo da Revisão", value="DESCREVA O MOTIVO DA REVISÃO AQUI")
    endereco_cliente = st.text_input("Endereço do Cliente", value="RUA EXEMPLO, 123 - BAIRRO - CIDADE/UF - CEP: 00000-000")
    
    c1, c2 = st.columns(2)
    with c1:
        fase = st.selectbox("Fase", ["BIFASICO", "MONOFASICO", "TRIFASICO"])
        custo_adm = st.number_input("Custo Administrativo (R$)", value=0.0, format="%.2f")
        data_inspecao = st.text_input("Data da Inspeção", value="28.05.2026")
    with c2:
        classe_consumo = st.text_input("Classe de Consumo", value="Residencial pleno")
        correcao_monetaria = st.number_input("Correção Monetária (R$)", value=0.0, format="%.2f")
        vencimento_carta = st.text_input("Vencimento da Carta", value="29.09.2023")

# -----------------------------------------------------------------------------
# 4. LEITURA, FILTRO DE BENEFICIÁRIA E SELEÇÃO DE CICLOS INTERATIVA
# -----------------------------------------------------------------------------
if arquivo_csv is not None and arquivo_excel2 is not None:
    try:
        try:
            df_csv = pd.read_csv(arquivo_csv, encoding='latin1', sep=None, engine='python')
        except Exception:
            df_csv = pd.read_csv(arquivo_csv, encoding='utf-8', sep=None, engine='python')

        df_csv['CICLO'] = df_csv.apply(lambda r: f"{int(r['MES_REF']):02d}/{int(r['ANO_REF'])}", axis=1)
        uc_csv_alvo = str(df_csv['UC'].iloc[-1]).zfill(15)

        xls2 = pd.ExcelFile(arquivo_excel2)
        aba_alvo = [s for s in xls2.sheet_names if 'ASSOCIACAO' in s or 'Planilha' in s]
        nome_aba = aba_alvo[0] if aba_alvo else xls2.sheet_names[0]
        df_excel2 = pd.read_excel(arquivo_excel2, sheet_name=nome_aba)

        df_excel2['UC_BENEFICIARIA_STR'] = df_excel2['UC_BENEFICIARIA'].astype(str).str.strip().str.zfill(15)
        lista_ucs_beneficiarias = sorted(df_excel2['UC_BENEFICIARIA_STR'].unique().tolist())

        st.divider()
        col_ben1, col_ben2 = st.columns([1, 1.8])

        with col_ben1:
            st.subheader("4. Seleção da UC Beneficiária")
            idx_default = 0
            for i, uc_b in enumerate(lista_ucs_beneficiarias):
                if uc_csv_alvo in uc_b or uc_b in uc_csv_alvo:
                    idx_default = i
                    break

            uc_beneficiaria_sel = st.selectbox(
                "Selecione a UC Beneficiária (Planilha 2):",
                options=lista_ucs_beneficiarias,
                index=idx_default
            )

        df_excel2_ben = df_excel2[df_excel2['UC_BENEFICIARIA_STR'] == uc_beneficiaria_sel].copy()
        
        df_excel2_ben['DT_LANC'] = pd.to_datetime(df_excel2_ben['DATA_LANÇAMENTO'], errors='coerce')
        df_excel2_ben['CICLO_LANC'] = df_excel2_ben['DT_LANC'].dt.strftime('%m/%Y')
        df_excel2_ben['QTD_FAT_NUM'] = pd.to_numeric(df_excel2_ben['QUANTIDADE_FATURADO'], errors='coerce').fillna(0).abs()

        agrupado_beneficiaria = df_excel2_ben.groupby('CICLO_LANC')['QTD_FAT_NUM'].sum().to_dict()

        df_csv['QUANTIDADE_FATURADO'] = df_csv['CICLO'].map(agrupado_beneficiaria).fillna(0.0)

        with col_ben2:
            st.subheader("5. Seleção de Ciclos (Tabela Interativa)")
            
            # Opção para alternar entre mostrar/ocultar ciclos com consumo zerado
            exibir_zerados = st.checkbox("👁️ Exibir todos os ciclos (incluindo consumos zerados)", value=False)

            df_tabela_selecao = df_csv[['CICLO', 'DATA_INICIAL', 'DATA_FINAL', 'QUANTIDADE_FATURADO']].copy()
            df_tabela_selecao['Incluir'] = df_tabela_selecao['QUANTIDADE_FATURADO'] > 0  # Pre-marca onde tem consumo

            # Oculta consumos zerados/vazios quando o checkbox está desmarcado
            if not exibir_zerados:
                df_tabela_selecao = df_tabela_selecao[df_tabela_selecao['QUANTIDADE_FATURADO'] > 0]

            # Renderiza como tabela interativa editável com checkboxes
            df_editado = st.data_editor(
                df_tabela_selecao,
                column_config={
                    "Incluir": st.column_config.CheckboxColumn("Incluir no Cálculo?", default=False),
                    "CICLO": st.column_config.TextColumn("Ciclo (Mês/Ano)", disabled=True),
                    "DATA_INICIAL": st.column_config.TextColumn("Data Início", disabled=True),
                    "DATA_FINAL": st.column_config.TextColumn("Data Fim", disabled=True),
                    "QUANTIDADE_FATURADO": st.column_config.NumberColumn("Consumo Faturado (kWh)", format="%.1f", disabled=True)
                },
                disabled=["CICLO", "DATA_INICIAL", "DATA_FINAL", "QUANTIDADE_FATURADO"],
                hide_index=True,
                use_container_width=True
            )

            ciclos_selecionados = df_editado[df_editado['Incluir'] == True]['CICLO'].tolist()

        df_filtrado = df_csv[df_csv['CICLO'].isin(ciclos_selecionados)].copy()

        st.info(f"📊 Foram selecionados **{len(df_filtrado)} ciclos** para a Beneficiária UC **{uc_beneficiaria_sel}**.")

        st.divider()

        # -----------------------------------------------------------------------------
        # 5. GERENCIAMENTO DE PROCESSAMENTO
        # -----------------------------------------------------------------------------
        col_btn1, col_btn2 = st.columns([1, 1])
        
        with col_btn1:
            btn_processar = st.button("🚀 Processar e Gerar Planilha + Documento Word", type="primary")
        
        if 'processado' in st.session_state and st.session_state['processado']:
            with col_btn2:
                if st.button("🔄 Refazer / Limpar Arquivos Gerados"):
                    st.session_state['processado'] = False
                    st.session_state['excel_buffer'] = None
                    st.session_state['word_buffer'] = None
                    st.session_state['uc_beneficiaria_nome'] = ""
                    st.rerun()

        if btn_processar:
            if len(df_filtrado) == 0:
                st.error("Por favor, selecione pelo menos 1 ciclo para processar.")
            else:
                nome_modelo_excel = 'PLANILHA DE MODELO.xlsx'
                if not os.path.exists(nome_modelo_excel):
                    nome_modelo_excel = 'PLANILHA DE CALCULO 286261501245 (1).xlsx'

                if not os.path.exists(nome_modelo_excel):
                    st.error(f"Arquivo modelo do Excel não foi encontrado no diretório!")
                else:
                    wb = openpyxl.load_workbook(nome_modelo_excel)
                    
                    if hasattr(wb, '_external_links'):
                        wb._external_links.clear()

                    ws = wb['Planilha1']

                    # Captura os rótulos (labels) fixos do template nas linhas padrão (serão realocados)
                    def _ler_label(col, row):
                        try:
                            val = ws[f"{col}{row}"].value
                            return val if val is not None else ""
                        except Exception:
                            return ""

                    template_labels = {
                        ('E', 33): _ler_label('E', 33),
                        ('E', 34): _ler_label('E', 34),
                        ('E', 35): _ler_label('E', 35),
                        ('E', 36): _ler_label('E', 36),
                        ('K', 33): _ler_label('K', 33),
                        ('K', 34): _ler_label('K', 34),
                        ('K', 39): _ler_label('K', 39),
                    }

                    cliente_nome = str(df_filtrado['NOMECLIENTE'].iloc[-1])
                    uc_numero = str(df_filtrado['UC'].iloc[-1])

                    # 1. Limpa a tabela de ciclos (área dinâmica a partir da linha 16)
                    START_ROW = 16
                    TEMPLATE_ROWS = 9
                    total_ciclos = len(df_filtrado)
                    clear_until = START_ROW + max(TEMPLATE_ROWS, total_ciclos) + 2
                    for r in range(START_ROW, clear_until + 1):
                        for col_letra in ['B', 'C', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M']:
                            escrever_celula(ws, f'{col_letra}{r}', None)

                    # 2. Cabeçalho e Dados Cadastrais
                    escrever_celula(ws, 'M3', num_inspecao)
                    escrever_celula(ws, 'D7', uc_numero)
                    escrever_celula(ws, 'G7', cliente_nome)
                    escrever_celula(ws, 'D8', endereco_cliente)
                    escrever_celula(ws, 'E9', classe_consumo)
                    escrever_celula(ws, 'K9', fase)
                    escrever_celula(ws, 'E11', motivo_revisao)

                    dt_ini_global = str(df_filtrado['DATA_INICIAL'].iloc[0])
                    dt_fim_global = str(df_filtrado['DATA_FINAL'].iloc[-1])
                    escrever_celula(ws, 'D12', f"{dt_ini_global} a {dt_fim_global}")
                    escrever_celula(ws, 'K12', str(len(df_filtrado)))

                    # 3. Preenchimento da Tabela de Cálculo (começa em START_ROW e expande conforme necessário)
                    linha_atual = START_ROW
                    total_kwh_diferenca = 0.0
                    total_valor_consumo = 0.0

                    for _, row in df_filtrado.iterrows():
                        mes_ano = row['CICLO']
                        ano_ciclo = str(row['ANO_REF'])
                        data_ini = str(row.get('DATA_INICIAL', ''))
                        data_fim = str(row.get('DATA_FINAL', ''))

                        dias_calculados = calcular_dias(data_ini, data_fim)

                        kwh_faturado = float(row.get('QUANTIDADE_FATURADO', 0.0))
                        
                        config_ano = configs_salvas.get(ano_ciclo, configs_salvas["2026"])
                        tarifa_ciclo = float(config_ano.get("TARIFA", 0.8494))

                        diferenca_kwh = kwh_faturado
                        valor_diferenca = round(diferenca_kwh * tarifa_ciclo, 2)

                        total_kwh_diferenca += diferenca_kwh
                        total_valor_consumo += valor_diferenca

                        escrever_celula(ws, f'B{linha_atual}', mes_ano)
                        escrever_celula(ws, f'C{linha_atual}', "Compensação créditos")
                        escrever_celula(ws, f'E{linha_atual}', data_ini)
                        escrever_celula(ws, f'F{linha_atual}', data_fim)
                        if dias_calculados is not None:
                            escrever_celula(ws, f'G{linha_atual}', dias_calculados)
                            escrever_celula(ws, f'H{linha_atual}', dias_calculados)
                        
                        escrever_celula(ws, f'I{linha_atual}', diferenca_kwh)
                        escrever_celula(ws, f'J{linha_atual}', 0)
                        escrever_celula(ws, f'K{linha_atual}', f"=I{linha_atual}-J{linha_atual}")
                        escrever_celula(ws, f'L{linha_atual}', tarifa_ciclo)
                        escrever_celula(ws, f'M{linha_atual}', valor_diferenca)

                        linha_atual += 1

                    # linha_atual agora aponta para a próxima linha disponível após os ciclos
                    linha_fim = linha_atual - 1

                    # 4. PREENCHIMENTO: Posicionamento fixo parcial e somatórios
                    # Garantir que 'TOTAL POR ESPECIFICAÇÃO' fique na linha 55 (ou abaixo dos ciclos se necessário)
                    desired_totals_row = 55
                    if linha_fim >= desired_totals_row:
                        totals_start = linha_fim + 2
                    else:
                        totals_start = desired_totals_row

                    # Escreve título centralizado e em negrito na linha totals_start
                    from openpyxl.styles import Font, Alignment

                    escrever_celula(ws, f'B{totals_start}', "TOTAL POR ESPECIFICAÇÃO")
                    try:
                        ws.merge_cells(start_row=totals_start, start_column=2, end_row=totals_start, end_column=12)
                    except Exception:
                        pass
                    cell_title = ws[f'B{totals_start}']
                    cell_title.font = Font(bold=True)
                    cell_title.alignment = Alignment(horizontal='center')

                    # Linha para 'Compensação créditos' permanece logo abaixo do título
                    escrever_celula(ws, f'B{totals_start+1}', "Compensação créditos")

                    # Coloca o rótulo 'kWh' na linha 36 (fixo) e soma total de QUANTIDADE_FATURADO em F36
                    try:
                        escrever_celula(ws, 'E36', 'kWh')
                        escrever_celula(ws, 'F36', f"{total_kwh_diferenca:,.0f}")
                    except Exception:
                        pass

                    # Ajusta também a fórmula SUMIF para a faixa dinâmica dos ciclos, se quiser manter na área de totals_start
                    try:
                        escrever_celula(ws, f'F{totals_start+1}', f"=SUMIF($C${START_ROW}:$D${linha_fim},B{totals_start+1},$K${START_ROW}:$K${linha_fim})")
                    except Exception:
                        pass

                    # 5. LANÇAMENTOS DA FATURA (ajusta linhas relativas conforme o deslocamento)
                    shift = totals_start - 25
                    ultimo_ano = str(df_filtrado['ANO_REF'].iloc[-1])
                    config_ultimo_ano = configs_salvas.get(ultimo_ano, configs_salvas["2026"])

                    valor_pis = round(total_valor_consumo * (config_ultimo_ano["PIS"] / 100), 2)
                    valor_cofins = round(total_valor_consumo * (config_ultimo_ano["COFINS"] / 100), 2)
                    valor_icms = round(total_valor_consumo * (config_ultimo_ano["ICMS"] / 100), 2)
                    valor_total_fatura = round(total_valor_consumo + valor_pis + valor_cofins + valor_icms + custo_adm + correcao_monetaria, 2)

                    # Reposiciona também os rótulos associados, copiando do template original quando possível
                    # Rótulos da coluna E (consumo / confins / custo admin / correcao)
                    escrever_celula(ws, f'E{33+shift}', template_labels.get(('E', 33), 'CONSUMO'))
                    escrever_celula(ws, f'E{34+shift}', template_labels.get(('E', 34), 'VALOR DO COFINS'))
                    escrever_celula(ws, f'E{35+shift}', template_labels.get(('E', 35), 'CUSTO ADMINISTRATIVO'))
                    escrever_celula(ws, f'E{36+shift}', template_labels.get(('E', 36), 'CORREÇÃO MONETÁRIA'))

                    # Rótulos da coluna K (PIS / ICMS). Não sobrescrever rótulos como VALOR DO EQUIPAMENTO.
                    escrever_celula(ws, f'K{33+shift}', template_labels.get(('K', 33), 'VALOR DO PIS'))
                    escrever_celula(ws, f'K{34+shift}', template_labels.get(('K', 34), 'VALOR DO ICMS'))

                    # Agora escreve os valores nas colunas previstas (F e L), mantendo alinhamento com os rótulos
                    # Localiza a seção "LANÇAMENTOS DA FATURA" e as colunas "Descrição" e "Valor (R$)"
                    def _find_cell_by_text(sheet, text):
                        kw = re.sub(r"\s+", " ", str(text).strip()).upper()
                        for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, max_col=sheet.max_column):
                            for cell in row:
                                try:
                                    if cell.value and kw in str(cell.value).upper():
                                        return cell
                                except Exception:
                                    continue
                        return None

                    lanc_cell = _find_cell_by_text(ws, 'LANÇAMENTOS DA FATURA')
                    left_desc_col = None
                    left_val_col = None
                    right_desc_col = None
                    right_val_col = None
                    labels_start_row = None

                    if lanc_cell:
                        header_row = lanc_cell.row
                        # procura 'Descrição' na linha abaixo do header
                        for c in range(1, ws.max_column + 1):
                            v = ws.cell(row=header_row + 1, column=c).value
                            if v and 'DESCRI' in str(v).upper():
                                left_desc_col = c
                                left_val_col = c + 1
                                break
                        # procura segunda ocorrência de 'Descrição' à direita
                        if left_desc_col:
                            for c in range(left_desc_col + 2, ws.max_column + 1):
                                v = ws.cell(row=header_row + 1, column=c).value
                                if v and 'DESCRI' in str(v).upper():
                                    right_desc_col = c
                                    right_val_col = c + 1
                                    break
                        labels_start_row = header_row + 2

                    # Listas à esquerda e direita
                    left_pairs = [
                        ("CONSUMO", formatar_moeda_br(total_valor_consumo)),
                        ("VALOR DO COFINS", formatar_moeda_br(valor_cofins)),
                        ("CUSTO ADMINISTRATIVO", formatar_moeda_br(custo_adm)),
                        ("CORREÇÃO MONETÁRIA", formatar_moeda_br(correcao_monetaria)),
                    ]
                    right_pairs = [
                        ("VALOR DO PIS", formatar_moeda_br(valor_pis)),
                        ("VALOR DO ICMS", formatar_moeda_br(valor_icms)),
                        ("VALOR TOTAL DA FATURA", formatar_moeda_br(valor_total_fatura)),
                    ]

                    placed = { }

                    if left_desc_col and labels_start_row:
                        r = labels_start_row
                        for label, val in left_pairs:
                            escrever_celula(ws, f"{get_column_letter(left_desc_col)}{r}", label)
                            escrever_celula(ws, f"{get_column_letter(left_val_col)}{r}", val)
                            placed[label] = True
                            r += 1

                    if right_desc_col and labels_start_row:
                        r = labels_start_row
                        for label, val in right_pairs:
                            escrever_celula(ws, f"{get_column_letter(right_desc_col)}{r}", label)
                            escrever_celula(ws, f"{get_column_letter(right_val_col)}{r}", val)
                            placed[label] = True
                            r += 1

                    # Se não localizou a área de lançamentos, tenta localizar labels isolados e escrever ao lado
                    def _find_label_cell_anywhere(sheet, keyword):
                        kw = re.sub(r"\s+", " ", str(keyword).strip()).upper()
                        for r in sheet.iter_rows(min_row=1, max_row=sheet.max_row, max_col=sheet.max_column):
                            for cell in r:
                                try:
                                    if cell.value and kw in str(cell.value).upper():
                                        return cell.row, cell.column
                                except Exception:
                                    continue
                        return None

                    # Fallback: write any missing items next to their found labels or to previous fallback positions
                    for label, val in left_pairs + right_pairs:
                        if placed.get(label):
                            continue
                        found = _find_label_cell_anywhere(ws, label)
                        if found:
                            row, col = found
                            escrever_celula(ws, f"{get_column_letter(col+1)}{row}", val)
                            placed[label] = True

                    # Último recurso: fallback para as posições relativas calculadas (mantém compatibilidade)
                    if not placed.get("CONSUMO", False):
                        escrever_celula(ws, f'F{33+shift}', formatar_moeda_br(total_valor_consumo))
                    if not placed.get("VALOR DO COFINS", False):
                        escrever_celula(ws, f'F{34+shift}', formatar_moeda_br(valor_cofins))
                    if not placed.get("CUSTO ADMINISTRATIVO", False):
                        escrever_celula(ws, f'F{35+shift}', formatar_moeda_br(custo_adm))
                    if not placed.get("CORREÇÃO MONETÁRIA", False):
                        escrever_celula(ws, f'F{36+shift}', formatar_moeda_br(correcao_monetaria))

                    if not placed.get("VALOR DO PIS", False):
                        escrever_celula(ws, f'L{33+shift}', formatar_moeda_br(valor_pis))
                    if not placed.get("VALOR DO ICMS", False):
                        escrever_celula(ws, f'L{34+shift}', formatar_moeda_br(valor_icms))
                    # VALOR TOTAL DA FATURA: procura o rótulo exato no template e escreve ao lado; se não encontrado, usa fallback L49
                    if not placed.get("VALOR TOTAL DA FATURA", False):
                        found_total = _find_label_cell_anywhere(ws, 'VALOR TOTAL DA FATURA')
                        if found_total:
                            row, col = found_total
                            escrever_celula(ws, f"{get_column_letter(col+1)}{row}", formatar_moeda_br(valor_total_fatura))
                        else:
                            # fallback para linha 49 coluna L
                            escrever_celula(ws, f'L49', formatar_moeda_br(valor_total_fatura))

                    # --- Forçar posicionamento final conforme solicitado pelo usuário ---
                    # Valores fixos em coluna F
                    escrever_celula(ws, f'F{33+shift}', formatar_moeda_br(total_valor_consumo))
                    escrever_celula(ws, f'F{34+shift}', formatar_moeda_br(valor_cofins))
                    escrever_celula(ws, f'F{35+shift}', formatar_moeda_br(custo_adm))
                    escrever_celula(ws, f'F{36+shift}', formatar_moeda_br(correcao_monetaria))

                    # Valores fixos em coluna L
                    escrever_celula(ws, f'L{33+shift}', formatar_moeda_br(valor_pis))
                    escrever_celula(ws, f'L{34+shift}', formatar_moeda_br(valor_icms))

                    # Rótulo VALOR DO EQUIPAMENTO em H45
                    escrever_celula(ws, 'H45', 'VALOR DO EQUIPAMENTO')

                    # Valor total da fatura em L49 (forçado)
                    escrever_celula(ws, 'L49', formatar_moeda_br(valor_total_fatura))

                    # Salvar Excel em Bytes
                    excel_buffer = io.BytesIO()
                    wb.save(excel_buffer)
                    excel_buffer.seek(0)

                    # Preenchimento Word
                    nome_modelo_word = 'CARTA_MODELO.docx'
                    if os.path.exists(nome_modelo_word):
                        doc = DocxTemplate(nome_modelo_word)
                        contexto_word = {
                            'uc_geradora': uc_geradora_input,
                            'num_inspecao': num_inspecao,
                            'cliente': cliente_nome,
                            'uc': uc_numero,
                            'endereco': endereco_cliente,
                            'vencimento': vencimento_carta,
                            'data_inspecao': data_inspecao,
                            'consumo_kwh': f"{total_kwh_diferenca:,.0f}".replace(',', '.'),
                            'valor_total': formatar_moeda_br(valor_total_fatura),
                            'periodo_inicio': dt_ini_global,
                            'periodo_fim': dt_fim_global
                        }
                        doc.render(contexto_word)
                        word_buffer = io.BytesIO()
                        doc.save(word_buffer)
                        word_buffer.seek(0)
                    else:
                        word_buffer = None

                    st.session_state['processado'] = True
                    st.session_state['excel_buffer'] = excel_buffer.getvalue()
                    st.session_state['word_buffer'] = word_buffer.getvalue() if word_buffer else None
                    st.session_state['uc_beneficiaria_nome'] = uc_beneficiaria_sel
                    st.rerun()

        # Exibe os botões de download com o Novo Padrão de Nomes Solicitado
        if st.session_state.get('processado', False):
            uc_ben = st.session_state['uc_beneficiaria_nome']
            st.success("✅ Arquivos gerados com sucesso com os nomes padronizados!")

            col_dl1, col_dl2 = st.columns(2)
            with col_dl1:
                st.download_button(
                    label="📥 Baixar Planilha Excel (.xlsx)",
                    data=st.session_state['excel_buffer'],
                    file_name=f"PLANILHA DE CALCULO ({uc_ben}).xlsx",  # NOVO PADRÃO
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            if st.session_state['word_buffer']:
                with col_dl2:
                    st.download_button(
                        label="📥 Baixar Notificação Word (.docx)",
                        data=st.session_state['word_buffer'],
                        file_name=f"CARTA IRREGULARIDADE - BENEFICIARIA - ({uc_ben}).docx",  # NOVO PADRÃO
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )

    except Exception as e:
        st.error(f"Ocorreu um erro ao processar os arquivos: {e}")
