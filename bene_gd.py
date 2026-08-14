import streamlit as st
import pandas as pd
import openpyxl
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
# FUNÇÕES AUXILIARES DE ESCRITA E BUSCA DINÂMICA DE RÓTULOS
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
    """
    Localiza dinamicamente o número da linha onde um determinado enunciado se encontra.
    col_num: 2 para Coluna B, 8 para Coluna H, etc.
    """
    texto_kw = texto_busca.strip().upper()
    for r in range(1, ws.max_row + 1):
        val = str(ws.cell(row=r, column=col_num).value or '').strip().upper()
        if texto_kw in val:
            return r
    return None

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

val_uc_geradora = ""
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
    
    uc_geradora_input = st.text_input("Nº da Unidade Consumidora GERADORA", value=val_uc_geradora, placeholder="Ex: 39051201230")
    num_inspecao = st.text_input("Nº da Inspeção / NS", value="", placeholder="Ex: 196126605 ou INSIRA SEU VALOR")
    motivo_revisao = st.text_input("Motivo da Revisão", value="", placeholder="Ex: Procedimento Irregular na Medição")
    endereco_cliente = st.text_input("Endereço do Cliente", value="", placeholder="Ex: RUA EXEMPLO, 123 - BAIRRO - CIDADE/UF - CEP: 00000-000")
    
    c1, c2 = st.columns(2)
    with c1:
        fase = st.selectbox("Fase", ["BIFASICO", "MONOFASICO", "TRIFASICO"])
        custo_adm = st.number_input("Custo Administrativo (R$)", value=0.0, format="%.2f")
        data_inspecao = st.text_input("Data da Inspeção", value="", placeholder="Ex: 28.05.2026")
    with c2:
        classe_consumo = st.text_input("Classe de Consumo", value="", placeholder="Ex: Residencial pleno")
        correcao_monetaria = st.number_input("Correção Monetária (R$)", value=0.0, format="%.2f")
        vencimento_carta = st.text_input("Vencimento da Carta", value="", placeholder="Ex: 29.09.2023")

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
            
            exibir_zerados = st.checkbox("👁️ Exibir todos os ciclos (incluindo consumos zerados)", value=False)

            df_tabela_selecao = df_csv[['CICLO', 'DATA_INICIAL', 'DATA_FINAL', 'QUANTIDADE_FATURADO']].copy()
            df_tabela_selecao['Incluir'] = df_tabela_selecao['QUANTIDADE_FATURADO'] > 0

            if not exibir_zerados:
                df_tabela_selecao = df_tabela_selecao[df_tabela_selecao['QUANTIDADE_FATURADO'] > 0]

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

                    # Captura a UC e o Nome do Cliente da Beneficiária Selecionada
                    uc_numero = str(uc_beneficiaria_sel).strip()

                    if 'NOME_OU_RAZAO_SOCIAL_BENEFICIARIA' in df_excel2_ben.columns and not df_excel2_ben['NOME_OU_RAZAO_SOCIAL_BENEFICIARIA'].dropna().empty:
                        cliente_nome = str(df_excel2_ben['NOME_OU_RAZAO_SOCIAL_BENEFICIARIA'].dropna().iloc[0]).strip()
                    elif 'NOMECLIENTE' in df_filtrado.columns and not df_filtrado['NOMECLIENTE'].dropna().empty:
                        cliente_nome = str(df_filtrado['NOMECLIENTE'].dropna().iloc[-1]).strip()
                    else:
                        cliente_nome = "CLIENTE NÃO IDENTIFICADO"

                    # Fallbacks para campos em branco do formulário
                    num_inspecao_val = num_inspecao.strip() if num_inspecao.strip() else "INSIRA SEU VALOR"
                    motivo_revisao_val = motivo_revisao.strip() if motivo_revisao.strip() else "DESCREVA O MOTIVO DA REVISÃO AQUI"
                    endereco_cliente_val = endereco_cliente.strip() if endereco_cliente.strip() else "RUA EXEMPLO, 123 - BAIRRO - CIDADE/UF - CEP: 00000-000"
                    data_inspecao_val = data_inspecao.strip() if data_inspecao.strip() else "28.05.2026"
                    classe_consumo_val = classe_consumo.strip() if classe_consumo.strip() else "Residencial pleno"
                    vencimento_carta_val = vencimento_carta.strip() if vencimento_carta.strip() else "29.09.2023"
                    uc_geradora_val = uc_geradora_input.strip() if uc_geradora_input.strip() else val_uc_geradora

                    # 1. Ajuste do número de linhas da tabela de ciclos (modelo padrão possui 16 linhas do 16 ao 31)
                    num_ciclos = len(df_filtrado)
                    TEMPLATE_CYCLE_ROWS = 16
                    delta = num_ciclos - TEMPLATE_CYCLE_ROWS

                    if delta > 0:
                        ws.insert_rows(32, amount=delta)
                    elif delta < 0:
                        ws.delete_rows(16 + num_ciclos, amount=abs(delta))

                    # 2. Cabeçalho e Dados Cadastrais na Planilha
                    escrever_celula(ws, 'M3', num_inspecao_val)
                    escrever_celula(ws, 'D7', uc_numero)
                    escrever_celula(ws, 'G7', cliente_nome)
                    escrever_celula(ws, 'D8', endereco_cliente_val)
                    escrever_celula(ws, 'E9', classe_consumo_val)
                    escrever_celula(ws, 'K9', fase)
                    escrever_celula(ws, 'E11', motivo_revisao_val)

                    dt_ini_global = str(df_filtrado['DATA_INICIAL'].iloc[0])
                    dt_fim_global = str(df_filtrado['DATA_FINAL'].iloc[-1])
                    escrever_celula(ws, 'D12', f"{dt_ini_global} a {dt_fim_global}")
                    escrever_celula(ws, 'K12', str(num_ciclos))

                    # 3. Preenchimento da Tabela de Cálculo (Linhas 16 até 15 + num_ciclos)
                    linha_atual = 16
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

                    linha_fim = linha_atual - 1

                    # 4. CORREÇÃO DA TABELA "TOTAL POR ESPECIFICAÇÃO" (CONFORME IMAGEM 2)
                    r_totais = buscar_linha_por_texto(ws, 2, "TOTAL POR ESPECIFICAÇÃO") or (32 + delta)
                    r_comp_cred = r_totais + 1

                    # Desmescla B:E e formata como na Imagem 2 (B:D = Texto, E = kWh, F = Somatório do Faturado)
                    cell_range_merged = f"B{r_comp_cred}:E{r_comp_cred}"
                    for rng in list(ws.merged_cells.ranges):
                        if f"B{r_comp_cred}" in rng.coord or f"E{r_comp_cred}" in rng.coord:
                            try:
                                ws.unmerge_cells(rng.coord)
                            except Exception:
                                pass

                    try:
                        ws.merge_cells(f"B{r_comp_cred}:D{r_comp_cred}")
                    except Exception:
                        pass

                    escrever_celula(ws, f'B{r_comp_cred}', "Compensação créditos")
                    escrever_celula(ws, f'E{r_comp_cred}', "kWh")
                    # Escreve o somatório exato de todos os faturados na Coluna F
                    escrever_celula(ws, f'F{r_comp_cred}', int(round(total_kwh_diferenca)))

                    # 5. CÁLCULO DOS IMPOSTOS E FATURA
                    ultimo_ano = str(df_filtrado['ANO_REF'].iloc[-1])
                    config_ultimo_ano = configs_salvas.get(ultimo_ano, configs_salvas["2026"])

                    valor_pis = round(total_valor_consumo * (config_ultimo_ano["PIS"] / 100), 2)
                    valor_cofins = round(total_valor_consumo * (config_ultimo_ano["COFINS"] / 100), 2)
                    valor_icms = round(total_valor_consumo * (config_ultimo_ano["ICMS"] / 100), 2)
                    valor_total_fatura = round(total_valor_consumo + valor_pis + valor_cofins + valor_icms + custo_adm + correcao_monetaria, 2)

                    # 6. PREENCHIMENTO DINÂMICO DOS VALORES AO LADO DE CADA ENUNCIADO (COLUNAS F E L)
                    r_consumo = buscar_linha_por_texto(ws, 2, "CONSUMO") or (40 + delta)
                    r_cofins = buscar_linha_por_texto(ws, 2, "VALOR DO COFINS") or (41 + delta)
                    r_custo = buscar_linha_por_texto(ws, 2, "CUSTO ADMINISTRATIVO") or (42 + delta)
                    r_correcao = buscar_linha_por_texto(ws, 2, "CORREÇÃO MONETÁRIA") or (43 + delta)

                    r_pis = buscar_linha_por_texto(ws, 8, "VALOR DO PIS") or (40 + delta)
                    r_icms = buscar_linha_por_texto(ws, 8, "VALOR DO ICMS") or (41 + delta)
                    r_total = buscar_linha_por_texto(ws, 8, "TOTAL DA FATURA") or (46 + delta)

                    # Grava na COLUNA F (ao lado dos enunciados da esquerda na coluna B)
                    escrever_celula(ws, f'F{r_consumo}', formatar_moeda_br(total_valor_consumo))
                    escrever_celula(ws, f'F{r_cofins}', formatar_moeda_br(valor_cofins))
                    escrever_celula(ws, f'F{r_custo}', formatar_moeda_br(custo_adm))
                    escrever_celula(ws, f'F{r_correcao}', formatar_moeda_br(correcao_monetaria))

                    # Grava na COLUNA L (ao lado dos enunciados da direita na coluna H)
                    escrever_celula(ws, f'L{r_pis}', formatar_moeda_br(valor_pis))
                    escrever_celula(ws, f'L{r_icms}', formatar_moeda_br(valor_icms))
                    escrever_celula(ws, f'L{r_total}', formatar_moeda_br(valor_total_fatura))

                    # Salvar Excel em Bytes
                    excel_buffer = io.BytesIO()
                    wb.save(excel_buffer)
                    excel_buffer.seek(0)

                    # Preenchimento Word
                    nome_modelo_word = 'CARTA_MODELO.docx'
                    if os.path.exists(nome_modelo_word):
                        doc = DocxTemplate(nome_modelo_word)
                        contexto_word = {
                            'uc_geradora': uc_geradora_val,
                            'num_inspecao': num_inspecao_val,
                            'cliente': cliente_nome,
                            'uc': uc_numero,
                            'endereco': endereco_cliente_val,
                            'vencimento': vencimento_carta_val,
                            'data_inspecao': data_inspecao_val,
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

        # Exibe os botões de download
        if st.session_state.get('processado', False):
            uc_ben = st.session_state['uc_beneficiaria_nome']
            st.success("✅ Arquivos gerados com sucesso! O campo 'TOTAL POR ESPECIFICAÇÃO' está idêntico à Imagem 2 com o somatório na Coluna F.")

            col_dl1, col_dl2 = st.columns(2)
            with col_dl1:
                st.download_button(
                    label="📥 Baixar Planilha Excel (.xlsx)",
                    data=st.session_state['excel_buffer'],
                    file_name=f"PLANILHA DE CALCULO ({uc_ben}).xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            if st.session_state['word_buffer']:
                with col_dl2:
                    st.download_button(
                        label="📥 Baixar Notificação Word (.docx)",
                        data=st.session_state['word_buffer'],
                        file_name=f"CARTA IRREGULARIDADE - BENEFICIARIA - ({uc_ben}).docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )

    except Exception as e:
        st.error(f"Ocorreu um erro ao processar os arquivos: {e}")
