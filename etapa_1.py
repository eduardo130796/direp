import streamlit as st
import pandas as pd
from openpyxl import load_workbook
import re
from rapidfuzz import process, fuzz
import io

st.set_page_config(page_title="Extração e Repactuação DPU", layout="wide")

st.title("📘 Sistema de Extração e Repactuação DPU")

# ============================================
# 🧩 ABA 1 - EXTRAÇÃO DE DADOS
# ============================================
aba1, aba2, aba3 = st.tabs(["📂 Extração DPU", "🧠 Repactuação Simplificada", "📄 Exportação / Resumo Oficial"])

with aba1:
    st.header("📂 Extração de Dados da Planilha DPU")

    arquivo = st.file_uploader("Envie a planilha DPU (.xlsx)", type=["xlsx"])

    def norm(x):
        return str(x).strip().lower() if x else ""

    def detectar_colunas(ws):
        for r in range(1, 15):
            vals = [str(ws.cell(row=r, column=c).value).lower() for c in range(1, 8)]
            if any("descr" in v for v in vals):
                return (2, 3, 4)
        return (2, 3, 4)

    def detectar_primeiro_modulo(ws):
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(row=r, column=c).value
                if val and re.search(r"^\s*m[óo]dulo\s+\d+", str(val), flags=re.I):
                    return r
        return 1

    def to_float(x):
        try:
            return float(str(x).replace(",", "."))
        except:
            return None

    if arquivo:
        with st.spinner("📖 Lendo e processando planilha..."):
            wb = load_workbook(arquivo, data_only=True)
            aba = "SERVENTE" if "SERVENTE" in wb.sheetnames else wb.sheetnames[0]
            ws = wb[aba]

            col_desc, col_perc, col_val = detectar_colunas(ws)
            linha_inicio = detectar_primeiro_modulo(ws)

            modulo_atual, submodulo_atual = None, None
            dados = []
            ignorar_resumo = False

            for r in range(linha_inicio, ws.max_row + 1):
                linha_valores = []

                # === CAPTURAR TEXTO DA LINHA (TRATANDO CÉLULAS MESCLADAS) ===
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(row=r, column=c)
                    valor = cell.value

                    # Se a célula estiver dentro de uma área mesclada, pegar o valor da célula superior esquerda
                    for merged_range in ws.merged_cells.ranges:
                        if cell.coordinate in merged_range:
                            valor = ws.cell(merged_range.min_row, merged_range.min_col).value
                            break

                    if valor:
                        linha_valores.append(str(valor).strip())

                linha_txt = " ".join(linha_valores).strip()
                linha_norm = linha_txt.lower()

                # --- IGNORAR OU REINICIAR AO ENCONTRAR 'RESUMO' ---
                if re.search(r"\b(resumo dos custos|resumo geral|resumo)\b", linha_norm):
                    # O texto "RESUMO DOS CUSTOS DE MÃO-DE-OBRA" marca o fim do módulo 6
                    modulo_atual = "RESUMO GERAL – CUSTOS DE MÃO-DE-OBRA"
                    submodulo_atual = None
                    ignorar_resumo = False  # queremos capturar o resumo
                    continue
                if ignorar_resumo and not re.search(r"m[óo]dulo\s+\d+", linha_norm):
                    continue
                if re.search(r"m[óo]dulo\s+\d+", linha_norm):
                    ignorar_resumo = False

                if re.search(r"^\s*m[óo]dulo\s+\d+", linha_txt, flags=re.I):
                    # Se estivermos dentro do módulo 6 e acharmos o resumo, não é módulo novo
                    if re.search(r"resumo dos custos", linha_norm):
                        continue
                    modulo_atual = linha_txt.strip()
                    submodulo_atual = None
                    continue

                # --- DETECTAR SUBMÓDULO (2.1, 2.2, etc.) ---
                primeira_coluna = str(ws.cell(row=r, column=1).value or "").strip()
                if re.match(r"^\d+\.\d+", primeira_coluna):
                    sub_titulo = ws.cell(row=r, column=2).value
                    submodulo_atual = (str(primeira_coluna) + " " + str(sub_titulo or "")).strip()
                    continue

                # --- OBTER DADOS PRINCIPAIS ---
                desc = ws.cell(row=r, column=col_desc).value
                perc = ws.cell(row=r, column=col_perc).value
                val = ws.cell(row=r, column=col_val).value

                # --- IGNORAR LINHAS VAZIAS ---
                if not desc and not perc and not val:
                    continue

                # --- IGNORAR LINHAS DE TOTALIZAÇÃO (MESMO EM CÉLULAS MESCLADAS) ---
                if re.search(r"\b(total|soma|subtotal|geral|encargos\s+totais|benef[ií]cios\s+totais)\b", linha_norm):
                    continue

                # --- CONVERTER VALORES ---
                perc_val = to_float(perc)
                val_num = to_float(val)

                # --- AJUSTAR NOMES DE MÓDULOS ---
                if modulo_atual:
                    modulo_atual = re.sub(r"(?i)engargos", "ENCARGOS", modulo_atual)
                    modulo_atual = re.sub(r"(?i)mena[ií]s", "MENSAIS", modulo_atual)

                # --- ADICIONAR AO RESULTADO ---
                dados.append({
                    "Módulo Principal": modulo_atual,
                    "Submódulo": submodulo_atual,
                    "Descrição": str(desc).strip() if desc else "",
                    "Percentual": perc_val,
                    "Valor": val_num
                })


            df_dpu = pd.DataFrame(dados)
            df_dpu = df_dpu[~((df_dpu["Descrição"] == "") & (df_dpu["Valor"].isna()))].reset_index(drop=True)

        st.success(f"✅ {len(df_dpu)} linhas capturadas da aba '{aba}' (com quadro-resumo ignorado)")

        # Armazenar em sessão
        st.session_state["df_dpu"] = df_dpu

        ## Botão opcional para download
        #buffer = io.BytesIO()
        #df_dpu.to_excel(buffer, index=False)
        #st.download_button(
        #    "📥 Baixar Planilha Extraída (.xlsx)",
        #    data=buffer.getvalue(),
        #    file_name="Planilha_DPU_Extraida_Final_Limpa.xlsx",
        #    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        #)
    else:
        st.info("🟡 Faça upload da planilha DPU para iniciar a extração.")

# ============================================
# 🧠 ABA 2 - REPACTUAÇÃO
# ============================================
# ============================================
# 🧠 ABA 2 - REPACTUAÇÃO INTUITIVA v7.3 (final)
# ============================================
def format_brl(value):
        """Formata números como moeda brasileira e trata NaN."""
        try:
            if pd.isna(value) or value is None or str(value).strip() == "":
                value = 0.0
            value = float(value)
            return f"R$ {value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        except Exception:
            return "R$ 0,00"


with aba2:
    st.markdown("## 🧠 Repactuação Intuitiva")
    st.caption("Os valores são ajustados conforme o tipo do item: diário (% sobre salário) ou mensal fixo.")

    if "df_dpu" not in st.session_state:
        st.warning("⚠️ Nenhum dado disponível. Volte à aba **Extração DPU** e carregue uma planilha primeiro.")
    else:
        df_dpu = st.session_state["df_dpu"].copy()

        # === SALÁRIO BASE ===
        st.markdown("### 💼 Salário Base")
        mask_salario = (
            df_dpu["Módulo Principal"].astype(str).str.contains("MÓDULO 1", case=False, na=False)
            & df_dpu["Descrição"].astype(str).str.contains("salário base", case=False, na=False)
        )
        df_salario = df_dpu[mask_salario]
        salario_atual = float(df_salario["Valor"].iloc[0]) if not df_salario.empty else 0.0

        c1, c2 = st.columns([2, 1])
        with c1:
            st.metric("💰 Salário Atual", f"R$ {salario_atual:,.2f}")
        with c2:
            salario_novo = st.number_input(
                "Novo Salário Base (R$)",
                min_value=0.0,
                value=salario_atual,
                step=10.0,
                format="%.2f"
            )

        st.markdown("---")
        st.markdown("### 📦 Benefícios (Módulo 2.3)")
        st.caption("**Regras:** Transporte = (diário × 2) − 6% do salário | Alimentação = diário × 22 | Percentuais usam o salário base.")

        
        # === FILTRO ===
        mask_benef = (
            df_dpu["Módulo Principal"].astype(str).str.contains("MÓDULO 2", case=False, na=False)
            & df_dpu["Submódulo"].astype(str).str.startswith("2.3", na=False)
        )
        df_benef = df_dpu[mask_benef].copy()

        def eh_transporte(desc: str) -> bool:
            """Retorna True se a descrição indicar vale-transporte."""
            return bool(re.search(r"transporte", str(desc), re.I))

        def eh_alimentacao(desc: str) -> bool:
            """Retorna True se a descrição indicar alimentação/refeição."""
            return bool(re.search(r"(refeiç|alimenta)", str(desc), re.I))

        def tipo_padrao(desc: str) -> str:
            """
            Define o tipo padrão do item pela descrição.
            Transporte/Alimentação → DIÁRIO; demais → MENSAL.
            """
            return "DIÁRIO" if (eh_transporte(desc) or eh_alimentacao(desc)) else "MENSAL"

        def calcula_previa_em_reais(
            tipo: str,
            base: float,
            desc: str,
            salario: float,
            dias_uteis: int = 22,
            travar_min_zero: bool = True
        ) -> float:
            """
            Calcula o valor mensal estimado (prévia) do item.

            REGRAS:
            - MENSAL → valor fixo em R$
            - DIÁRIO + TRANSPORTE → (base × 2 × dias_uteis) − (6% do salário)
            - DIÁRIO + ALIMENTAÇÃO → base × dias_uteis
            - DIÁRIO genérico (percentual) → (salário × base%) / 100
            """

            if str(tipo).upper() == "MENSAL":
                return round(base or 0.0, 2)

            base = float(base or 0.0)
            salario = float(salario or 0.0)

            # 🚍 Transporte: 2 viagens diárias, 22 dias úteis, desconto de 6% do salário
            if eh_transporte(desc):
                previa = (base * 2 * dias_uteis) - (salario * 0.06)
                if travar_min_zero:
                    previa = max(previa, 0.0)
                return round(previa, 2)

            # 🍽️ Alimentação: valor diário × dias úteis
            if eh_alimentacao(desc):
                previa = base * dias_uteis
                return round(previa, 2)

            # 📊 Demais diários: percentual sobre salário
            previa = (salario * base) / 100
            return round(previa, 2)
            

        # === VISUAL ===
        st.markdown("""
        <style>
            .benef-row {
                display: flex;
                align-items: center;
                justify-content: space-between;
                border-bottom: 1px solid #e0e0e0;
                padding: 6px 8px;
                transition: background 0.2s;
            }
            .benef-row:hover {
                background: #f9fafc;
            }
            .benef-desc { flex: 3; font-weight: 500; color: #222; }
            .benef-tipo { flex: 1; text-align: center; }
            .benef-valor { flex: 1; text-align: right; color: #444; }
            .benef-previsao { flex: 1; text-align: right; font-weight: 600; color: #000; }
            .benef-header {
                display: flex;
                font-weight: 600;
                color: #333;
                background: #f2f3f7;
                border-radius: 6px;
                padding: 6px 8px;
                margin-bottom: 4px;
            }
        </style>
        """, unsafe_allow_html=True)

        # Cabeçalho
        st.markdown("""
        <div class='benef-header'>
            <div style='flex:3;'>Descrição</div>
            <div style='flex:1;text-align:center;'>Tipo</div>
            <div style='flex:1;text-align:right;'>Valor Atual</div>
            <div style='flex:1;text-align:right;'>Novo Valor</div>
            <div style='flex:1;text-align:right;'>Prévia (R$)</div>
        </div>
        """, unsafe_allow_html=True)

        # === LOOP ===
        novos_valores = {}

        for _, row in df_benef.iterrows():
            nome = str(row["Descrição"])
            tipo_inicial = tipo_padrao(nome)
            valor_mensal = float(row["Valor"]) if pd.notna(row["Valor"]) else 0.0
            valor_percentual = float(row["Percentual"]) if pd.notna(row["Percentual"]) else 0.0

            col1, col2, col3, col4, col5 = st.columns([3, 1., 1, 1, 1])

            with col1:
                st.markdown(f"<div class='benef-desc'>{nome}</div>", unsafe_allow_html=True)

            with col2:
                tipo = st.radio(
                    "Tipo de cálculo",
                    options=["MENSAL", "DIÁRIO"],
                    index=1 if tipo_inicial == "DIÁRIO" else 0,
                    key=f"tipo_{nome}",
                    label_visibility="collapsed",
                    horizontal=True
                )

                

            valor_atual_base = valor_percentual if tipo == "DIÁRIO" else valor_mensal
            with col3:
                st.markdown(
                    f"<div class='benef-valor'>{f'R$ {valor_atual_base:,.2f}' if tipo == 'DIÁRIO' else f'R$ {valor_atual_base:,.2f}'}</div>",
                    unsafe_allow_html=True
                )

            with col4:
                novo_base = st.number_input(
                    "Novo Base",
                    min_value=0.0,
                    step=0.1 if tipo == "DIÁRIO" else 1.0,
                    value=valor_atual_base,
                    format="%.2f",
                    key=f"novo_{nome}",
                    label_visibility="collapsed"
                )

            previa = calcula_previa_em_reais(tipo, novo_base, nome, salario_novo)
            with col5:
                st.markdown(f"<div class='benef-previsao'>R$ {previa:,.2f}</div>", unsafe_allow_html=True)

            novos_valores[nome] = (tipo, novo_base, previa)

            # === ADICIONAR NOVOS BENEFÍCIOS ===
        st.markdown("---")
        st.markdown("### ➕ Adicionar Novos Benefícios")
        qtd = st.number_input("Quantidade", min_value=0, step=1)
        novos_bens = []
        for i in range(int(qtd)):
            n1, n2, n3 = st.columns([3, 1, 1])
            with n1:
                nome_nb = st.text_input(f"Descrição #{i+1}", key=f"nb_nome_{i}")
            with n2:
                modo_nb = st.toggle("📅 Diário (%)", value=False, key=f"modo_nb_{i}", label_visibility="collapsed")
                tipo_nb = "DIÁRIO" if modo_nb else "MENSAL"
                st.markdown(
                    f"<div style='text-align:center; font-size:13px; color:#666;'>{'📅 Diário (%)' if modo_nb else '💰 Mensal'}</div>",
                    unsafe_allow_html=True
                )
            with n3:
                valor_nb = st.number_input(f"Base #{i+1}", min_value=0.0, step=0.1 if modo_nb else 1.0, format="%.2f", key=f"nb_base_{i}")
            if nome_nb:
                previa_nb = calcula_previa_em_reais(tipo_nb, valor_nb, nome_nb, salario_novo)
                novos_bens.append({"nome": nome_nb, "tipo": tipo_nb, "base": valor_nb, "previa": previa_nb})

        # === EXCEÇÃO MANUAL ===
        st.markdown("---")
        st.markdown("### 🔧 Exceção Manual (qualquer linha da planilha)")
        lista_itens = df_dpu["Descrição"].dropna().tolist()
        item_exc = st.selectbox("Item para exceção", ["Nenhum"] + lista_itens)
        exc_info = None
        if item_exc != "Nenhum":
            linha_exc = df_dpu[df_dpu["Descrição"] == item_exc].iloc[0]
            valor_exc_valor = float(linha_exc.get("Valor", 0.0) or 0.0)
            valor_exc_perc = float(linha_exc.get("Percentual", 0.0) or 0.0)
            c1, c2, c3 = st.columns([2, 1, 1])
            modo_exc = c1.toggle("📅 Diário (%)", value=False, key="modo_exc")
            tipo_exc = "DIÁRIO" if modo_exc else "MENSAL"
            base_exc = valor_exc_perc if modo_exc else valor_exc_valor
            novo_base_exc = c2.number_input("Novo base", min_value=0.0, value=base_exc, step=0.1 if modo_exc else 1.0, format="%.2f")
            previa_exc = calcula_previa_em_reais(tipo_exc, novo_base_exc, item_exc, salario_novo)
            c3.metric("Prévia (R$)", f"R$ {previa_exc:,.2f}")
            exc_info = (item_exc, tipo_exc, novo_base_exc, previa_exc)

        

       # ============================================
        # 💾 SALVAR ALTERAÇÕES + VISUALIZAÇÃO (ABA 2)
        # ============================================

        st.markdown("---")
        col_save, col_vis = st.columns([1, 2])
        with col_save:
            salvar_clicked = st.button("💾 Salvar Alterações", use_container_width=True)

        def montar_df_final(_df_dpu, _df_benef, _novos_valores, _novos_bens, _mask_salario, _df_salario, _salario_novo, _exc_info):
            import re
            import pandas as pd

            df_final_local = _df_dpu.copy()
            df_final_local["Valor Original"] = df_final_local["Valor"]
            df_final_local["Valor Novo (CCT)"] = df_final_local["Valor"]
            df_final_local["Observação"] = ""

            # =====================================================
            # 🧱 1. Atualização básica
            # =====================================================

            # Salário base
            if not _df_salario.empty:
                df_final_local.loc[_mask_salario, "Valor Novo (CCT)"] = _salario_novo
                df_final_local.loc[_mask_salario, "Observação"] = "Salário base atualizado"

            # Benefícios existentes
            for nome_b, (tipo_b, base_b, previa_b) in _novos_valores.items():
                idx = df_final_local[
                    df_final_local["Descrição"].astype(str).str.contains(re.escape(nome_b), case=False, na=False)
                ].index
                if len(idx) > 0:
                    i = idx[0]
                    df_final_local.at[i, "Valor Novo (CCT)"] = previa_b
                    df_final_local.at[i, "Observação"] = f"Atualizado automaticamente ({tipo_b.lower()})"

            # Exceção manual (se houver)
            if _exc_info:
                item_exc, tipo_exc, base_exc, previa_exc = _exc_info
                idx_exc = df_final_local[df_final_local["Descrição"] == item_exc].index
                if len(idx_exc) > 0:
                    j = idx_exc[0]
                    df_final_local.at[j, "Valor Novo (CCT)"] = previa_exc
                    df_final_local.at[j, "Observação"] = "Exceção manual"

            # Novos benefícios inseridos
            if not _df_benef.empty:
                pos = _df_benef.index.max() + 1
                submod = _df_benef.iloc[0]["Submódulo"]
                modulo = _df_benef.iloc[0]["Módulo Principal"]
            else:
                pos = df_final_local.index.max() + 1
                submod = "2.3 Benefícios Mensais e Diários"
                modulo = "MÓDULO 2 – ENCARGOS E BENEFÍCIOS ANUAIS, MENSAIS E DIÁRIOS"

            novas_linhas = []
            for nb in _novos_bens:
                novas_linhas.append({
                    "Módulo Principal": modulo,
                    "Submódulo": submod,
                    "Descrição": nb["nome"],
                    "Valor Original": 0.0,
                    "Valor Novo (CCT)": nb["previa"],
                    "Observação": f"Novo benefício ({nb['tipo']})"
                })
            if novas_linhas:
                df_final_local = pd.concat(
                    [df_final_local.iloc[:pos], pd.DataFrame(novas_linhas), df_final_local.iloc[pos:]],
                    ignore_index=True
                )

            # =====================================================
            # ⚙️ 2. Regras dinâmicas escaláveis
            # =====================================================
            formulas_por_item = {
                # 🔹 Itens baseados no salário direto
                r"^13(?:º|o)\s*(?:\(\s*d[ée]cimo\s+terceiro\s*\))?\s*sal[áa]rio$": "valor_modulo(1) * perc(row)",
                r"^Férias e Adicional de Férias$": "valor_modulo(1) * perc(row)",

                # 🔹 Encargos sobre a remuneração + submódulo 2.1
                r"^INSS$": "(valor_modulo(1) + valor_submodulo(r'^2\\.1')) * perc(row)",
                r"^Salário Educação$": "(valor_modulo(1) + valor_submodulo(r'^2\\.1')) * perc(row)",
                r"^SAT - Seguro Acidente do Trabalho$": "(valor_modulo(1) + valor_submodulo(r'^2\\.1')) * perc(row)",
                r"^SESC ou SESI$": "(valor_modulo(1) + valor_submodulo(r'^2\\.1')) * perc(row)",
                r"^SENAI - SENAC$": "(valor_modulo(1) + valor_submodulo(r'^2\\.1')) * perc(row)",
                r"^SEBRAE$": "(valor_modulo(1) + valor_submodulo(r'^2\\.1')) * perc(row)",
                r"^INCRA$": "(valor_modulo(1) + valor_submodulo(r'^2\\.1')) * perc(row)",
                r"^FGTS$": "(valor_modulo(1) + valor_submodulo(r'^2\\.1')) * perc(row)",

                # 🔹 Avisos prévios
                r"^Aviso Prévio Indenizado$": "valor_modulo(1) * perc(row)",
                r"^Incidência do FGTS sobre Aviso Prévio Indenizado$": (
                    "valor_item(r'^Aviso Prévio Indenizado$') * percentual_item(r'^FGTS$')"
                ),
                r"^Multa sobre FGTS e contribuições sociais sobre o Aviso Prévio Indenizado$": (
                    "valor_modulo(1) * perc(row)"
                ),

                r"^Aviso Prévio Trabalhado$": "valor_modulo(1) * perc(row)",
                r"^Incidência dos encargos do submódulo 2.2 sobre Aviso Prévio Trabalhado$": (
                    "valor_item(r'^Aviso Prévio Trabalhado$') * percentual_submodulo('2.2')"
                ),
                r"^Multa sobre FGTS e contribuições sociais sobre o Aviso Prévio Trabalhado$": (
                            "valor_modulo(1) * perc(row)"
                        ),
                # 🔹 Ausencias Legais
                r"^Férias$": "valor_modulo(1) * perc(row)",
                r"^Ausências Legais$": "valor_modulo(1) * perc(row)",
                r"^Licença Paternidade$": "valor_modulo(1) * perc(row)",
                r"^Ausência por Acidente de trabalho$": "valor_modulo(1) * perc(row)",
                r"^Afastamento Maternidade$": "valor_modulo(1) * perc(row)",
                r"^Auxílio Doença$": "valor_modulo(1) * perc(row)",
                
                # 🔹 Custos indiretos
                r"^Custos Indiretos$": "valor_total_por_empregado((1,2,3,4,5))  * perc(row)",
                r"^Lucro$": "(valor_modulo(1) + valor_modulo(2) + valor_modulo(3) + valor_modulo(4) + valor_modulo(5) + valor_item(r'^Custos Indiretos$'))  * perc(row)",
                r"^C\.1\s+Tributos\s+Federais.*$": "valor_total_por_empregado((1,2,3,4,5,6)) * perc(row)",
                r"^C\.2\s+Tributos\s+Estaduais.*$": "valor_total_por_empregado((1,2,3,4,5,6)) * perc(row)",
                r"^C\.3\s+Tributos\s+Municipais.*$": "valor_total_por_empregado((1,2,3,4,5,6)) * perc(row)",
            }
            def aplicar_formulas(df, formulas, salario_base):
                def _first(series):
                    return series.iloc[0] if not series.empty else 0
            
                import math
                def valor_total_por_empregado(modulos=(1, 2, 3, 4, 5, 6)):
                    pat = "|".join([rf"M[ÓO]DULO\s*{m}\b" for m in modulos])
                    mask = df["Módulo Principal"].astype(str).str.contains(pat, case=False, na=False)
                    return float(df.loc[mask, "Valor Novo (CCT)"].fillna(0).sum())

                def valor_item(pattern):
                    # pattern é REGEX (ex.: r'^Aviso Prévio Indenizado$')
                    mask = df["Descrição"].astype(str).apply(lambda s: re.search(pattern, s, re.I) is not None)
                    if mask.any():
                        return float(df.loc[mask, "Valor Novo (CCT)"].fillna(0).sum())
                    return 0.0

                def valor_submodulo(prefixo_ou_nome):
                    # Aceita prefixo numérico (ex.: r'^2\.1') OU nome inteiro
                    pat = prefixo_ou_nome if isinstance(prefixo_ou_nome, str) else str(prefixo_ou_nome)
                    mask = df["Submódulo"].astype(str).apply(lambda s: re.search(pat, s, re.I) is not None)
                    return float(df.loc[mask, "Valor Novo (CCT)"].fillna(0).sum())

                def valor_modulo(num):
                    # match “MÓDULO 1” exatamente (ignora acentos/hífens extras usando regex)
                    pat = rf"^M[ÓO]DULO\s*{int(num)}\b"
                    mask = df["Módulo Principal"].astype(str).apply(lambda s: re.search(pat, s, re.I) is not None)
                    return float(df.loc[mask, "Valor Novo (CCT)"].fillna(0).sum())

                def percentual_item(pattern):
                    # pattern é REGEX (ex.: r'^FGTS$')
                    mask = df["Descrição"].astype(str).apply(lambda s: re.search(pattern, s, re.I) is not None)
                    if not mask.any():
                        return 0.0
                    p = _first(df.loc[mask, "Percentual"].fillna(0))
                    # normaliza string com vírgula se existir
                    p = float(str(p).replace(",", "."))
                    return (p / 100.0) if p > 1 else p

                def perc(row):
                    # usa o percentual da própria linha (se existir)
                    try:
                        v = str(row.get("Percentual", 0)).replace(",", ".")
                        v = float(v)
                        return (v / 100.0) if v > 1 else v
                    except Exception:
                        return 0.0
                    
                def percentual_submodulo(nome_sub):
                    """
                    Retorna o somatório dos percentuais de todas as linhas de um submódulo.
                    Aceita nome completo ('2.1 Encargos Anuais') ou prefixo ('2.1').
                    """

                    nome_sub = str(nome_sub).strip()
                    if nome_sub == "" or nome_sub.lower() == "nan":
                        return 0.0

                    # 🔹 pega o prefixo numérico (ex: '2.1' de '2.1 Encargos Anuais')
                    prefixo = nome_sub.split()[0]

                    # 🔹 cria máscara que considera início do submódulo OU nome completo
                    mask = (
                        df["Submódulo"].astype(str).str.startswith(prefixo, na=False)
                        | df["Submódulo"].astype(str).str.contains(nome_sub, case=False, na=False)
                    )

                    if not mask.any() or "Percentual" not in df.columns:
                        return 0.0

                    # 🔹 converte todos os percentuais para float e soma
                    try:
                        total_percentual = (
                            df.loc[mask, "Percentual"]
                            .astype(str)
                            .str.replace(",", ".", regex=False)
                            .astype(float)
                            .fillna(0)
                            .sum()
                        )
                        # se vier em %, divide por 100
                        return total_percentual / 100 if total_percentual > 1 else total_percentual
                    except Exception as e:
                        st.warning(f"⚠️ Erro ao somar percentuais do submódulo '{nome_sub}': {e}")
                        return 0.0

                # ============================================================
                # 🔁 LOOP INTELIGENTE COM DEPENDÊNCIAS (multi-pass)
                # ============================================================
                mudou = True
                max_iter = 10  # evita loop infinito
                iter_count = 0

                while mudou and iter_count < max_iter:
                    mudou = False
                    iter_count += 1

                    for i, row in df.iterrows():
                        desc = str(row.get("Descrição", ""))
                        # pular linhas de título (como "Tributos")
                        if re.fullmatch(r"(?i)^(Tributos|Encargos|Benefícios).*$", desc):
                            continue
                        # encontra fórmula correspondente
                        # Normalizador simples
                        def _norm(s: str) -> str:
                            s = str(s or "").strip()
                            return re.sub(r"\s+", " ", s, flags=re.I)

                        norm_desc = _norm(desc)

                        # Agora as chaves do dicionário são REGEX ANCORADOS que exigem match exato
                        formula = None
                        for pattern, f in formulas.items():
                            if re.fullmatch(pattern, norm_desc, flags=re.I):
                                formula = f
                                break
                        if not formula:
                            continue

                        try:
                            # executa a fórmula com o contexto atual
                            
                            valor = eval(
                                formula,
                                {},
                                {
                                    "salario_base": salario_base,
                                    "valor_modulo": valor_modulo,
                                    "valor_submodulo": valor_submodulo,
                                    "valor_item": valor_item,
                                    "percentual_item": percentual_item,
                                    "percentual_submodulo": percentual_submodulo,
                                    "valor_total_por_empregado": valor_total_por_empregado,
                                    "perc": perc,
                                    "row": row,
                                    "math": math,
                                },
                            )

                            valor = round(float(valor), 2)

                            # se o valor mudou, atualiza e marca como alterado
                            if not math.isclose(df.at[i, "Valor Novo (CCT)"], valor, rel_tol=1e-6):
                                df.at[i, "Valor Novo (CCT)"] = valor
                                mudou = True

                            df.at[i, "Observação"] = "Calculado via fórmula dinâmica"

                        except Exception as e:
                            df.at[i, "Observação"] = f"Erro na fórmula ({e})"

                # diferença final
                df["Diferença (R$)"] = (
                    df["Valor Novo (CCT)"].fillna(0) - df["Valor Original"].fillna(0)
                ).round(2)

                return df

            df_final_local = aplicar_formulas(df_final_local, formulas_por_item, salario_base=_salario_novo)
            # =====================================================
            # 🔹 3. Calcula diferença final
            # =====================================================
            df_final_local["Diferença (R$)"] = (
                df_final_local["Valor Novo (CCT)"].fillna(0) - df_final_local["Valor Original"].fillna(0)
            ).round(2)

            return df_final_local


        # --- Se clicou Salvar: persiste em session_state e mostra feedback ---
        if salvar_clicked:
            df_final_salvo = montar_df_final(
                df_dpu, df_benef, novos_valores, novos_bens, mask_salario, df_salario, salario_novo, exc_info
            )
            st.session_state["df_final"] = df_final_salvo
            st.session_state["salario_base_valor"] = salario_novo
            st.success("✅ Alterações salvas! A visualização comparativa está disponível abaixo.")

        # --- VISUALIZAÇÃO FINAL UNIFICADA (com totais e resumo geral aprimorado) ---


with aba3:
    
    st.caption("Visualização hierárquica e moderna com totais por módulo, submódulo e resumo final.")

    if "df_final" not in st.session_state:
        st.info("ℹ️ Salve as alterações primeiro para visualizar a comparação.")
    else:
        import re, unicodedata

        # --- Base de dados ---
        df_show = st.session_state["df_final"].copy()
        df_show["Módulo Principal"] = df_show["Módulo Principal"].fillna("Não definido")
        df_show["Submódulo"] = df_show["Submódulo"].fillna("")

        # ============================================================
        # 🔹 FUNÇÕES AUXILIARES
        # ============================================================
        def normalizar(texto: str) -> str:
            """Remove acentos e normaliza para comparações"""
            texto = str(texto or "").upper()
            texto = ''.join(c for c in unicodedata.normalize('NFD', texto) if unicodedata.category(c) != 'Mn')
            return re.sub(r'\s+', ' ', texto).strip()

        def linha_total(mod, sub, label, df):
            """Cria o dicionário com total de valores"""
            total_orig = df["Valor Original"].fillna(0).sum()
            total_novo = df["Valor Novo (CCT)"].fillna(0).sum()
            return {
                "Módulo Principal": mod,
                "Submódulo": sub,
                "Descrição": label,
                "Valor Original": round(total_orig, 2),
                "Valor Novo (CCT)": round(total_novo, 2),
                "Diferença (R$)": round(total_novo - total_orig, 2),
            }

        def titulo_mod_curto(mod):
            """Extrai o nome resumido do módulo"""
            m = re.search(r"(M[ÓO]DULO\s*\d+)", str(mod), flags=re.I)
            return m.group(1).upper() if m else str(mod).split("–")[0].strip().upper()

        def nome_mod_formatado(num: int, modules_dict, names_dict):
            """Escolhe o nome final do módulo (prioriza o da planilha)"""
            return names_dict.get(num, modules_dict.get(num, {}).get("desc", f"Módulo {num}"))

        # ============================================================
        # 🔸 ETAPA 1: MONTAGEM DOS MÓDULOS
        # ============================================================
        # Remove o resumo da planilha
        df_show = df_show[~df_show["Módulo Principal"].astype(str).str.contains("RESUMO", case=False, na=False)]

        linhas_html = []
        totais_modulos = []
        # 🔹 Normaliza e limpa nomes duplicados no campo "Módulo Principal"
        def limpar_nome_modulo(texto):
            if pd.isna(texto):
                return ""
            texto = str(texto)
            # Remove repetições consecutivas do mesmo texto (ex: "ABC ABC ABC")
            partes = texto.split("MÓDULO")
            if len(partes) > 2:
                # Mantém só a primeira ocorrência de "MÓDULO"
                texto = "MÓDULO" + partes[1]
            # Remove repetições exatas duplicadas (com espaços)
            texto = re.sub(r"(M[ÓO]DULO\s*\d+\s*[-–]\s*[^M]+)(?:\s*\1)+", r"\1", texto, flags=re.I)
            return texto.strip()

        df_show["Módulo Principal"] = df_show["Módulo Principal"].apply(limpar_nome_modulo)

        for mod, df_mod in df_show.groupby("Módulo Principal", sort=False):
            # Evita repetição: pega o nome “limpo” (sem duplicar por join acidental)
            mod_nome = str(mod).strip().split("MÓDULO")[-1]
            mod_formatado = f"MÓDULO{mod_nome}" if not mod.upper().startswith("MÓDULO") else mod

            # Adiciona o cabeçalho do módulo apenas uma vez
            linhas_html.append(f"""
                <tr class='linha-modulo'>
                    <td colspan='5'>🧩 <b>{mod_formatado}</b></td>
                </tr>
            """)

            # Submódulos
            for sub, df_sub in df_mod.groupby("Submódulo", sort=False):
                if sub:
                    linhas_html.append(f"<tr class='linha-sub'><td colspan='5'>📁 <b>{sub}</b></td></tr>")
                for _, r in df_sub.iterrows():
                    dif = float(r.get("Diferença (R$)", 0) or 0)
                    diff_class = "diff-pos" if dif > 0 else "diff-neg" if dif < 0 else "diff-zero"
                    linhas_html.append(f"""
                        <tr>
                            <td class='col-desc'>{r['Descrição']}</td>
                            <td class='col-money'>{r.get('Percentual', '') if not pd.isna(r.get('Percentual', '')) else ''}</td>
                            <td class='col-money'>{format_brl(r['Valor Original'])}</td>
                            <td class='col-money'>{format_brl(r['Valor Novo (CCT)'])}</td>
                            <td class='col-money {diff_class}'>{format_brl(dif)}</td>
                            <td class='col-obs'>{r.get('Observação','')}</td>
                        </tr>
                    """)

                tot_sub = linha_total(mod, sub, f"🔹 TOTAL {sub}" if sub else "TOTAL", df_sub)
                linhas_html.append(f"""
                    <tr class='linha-total-sub'>
                        <td><b>{tot_sub["Descrição"]}</b></td>
                        <td class='col-money'></td>
                        <td class='col-money'><b>{format_brl(tot_sub['Valor Original'])}</b></td>
                        <td class='col-money'><b>{format_brl(tot_sub['Valor Novo (CCT)'])}</b></td>
                        <td class='col-money'><b>{format_brl(tot_sub['Diferença (R$)'])}</b></td>
                        <td></td>
                    </tr>
                """)

            # Total do módulo
            df_mod_limpo = df_mod[~df_mod["Descrição"].str.contains("TOTAL", case=False, na=False)]
            total_mod = linha_total(mod, "", f"🔸 TOTAL {titulo_mod_curto(mod)}", df_mod_limpo)
            totais_modulos.append(total_mod)
            linhas_html.append(f"""
                <tr class='linha-total-mod'>
                    <td><b>{total_mod['Descrição']}</b></td>
                    <td class='col-money'></td>
                    <td class='col-money'><b>{format_brl(total_mod['Valor Original'])}</b></td>
                    <td class='col-money'><b>{format_brl(total_mod['Valor Novo (CCT)'])}</b></td>
                    <td class='col-money'><b>{format_brl(total_mod['Diferença (R$)'])}</b></td>
                    <td></td>
                </tr>
            """)

        # ============================================================
        # ✅ ETAPA 2: RESUMO GERAL (usando nomes da planilha)
        # ============================================================
        df_resumo_original = st.session_state["df_final"][
            st.session_state["df_final"]["Módulo Principal"].astype(str).str.contains("RESUMO", case=False, na=False)
        ].copy()

        # Mapeia nomes e totais por módulo
        modules_by_num, names_by_num = {}, {}
        for t in totais_modulos:
            mod_name = normalizar(t["Módulo Principal"])
            m = re.search(r"MODULO\s*(\d+)", mod_name)
            num = int(m.group(1)) if m else 999
            modules_by_num[num] = {
                "desc": t["Módulo Principal"],
                "orig": t["Valor Original"],
                "novo": t["Valor Novo (CCT)"],
                "dif": t["Diferença (R$)"]
            }

        for _, r in df_resumo_original.iterrows():
            desc = str(r.get("Descrição", "")).strip()
            m = re.search(r"M[ÓO]DULO\s*(\d+)", desc, flags=re.I)
            if m:
                names_by_num[int(m.group(1))] = desc

        # Cabeçalho
        linhas_html.append("<tr class='linha-resumo'><td colspan='5'>📘 <b>RESUMO GERAL – CUSTOS DE MÃO-DE-OBRA</b></td></tr>")

        # Resumo A..F + Totais
        total_geral_orig = total_geral_novo = 0
        for n in [1,2,3,4,5,6]:
            if n in modules_by_num:
                vals = modules_by_num[n]
                diff_class = "diff-pos" if vals["dif"] > 0 else "diff-neg" if vals["dif"] < 0 else "diff-zero"
                label = f"{chr(64 + n)} {nome_mod_formatado(n, modules_by_num, names_by_num)}"
                linhas_html.append(f"""
                    <tr class='linha-resumo-item'>
                        <td>{label}</td>
                        <td class='col-money'></td>
                        <td class='col-money'>{format_brl(vals['orig'])}</td>
                        <td class='col-money'>{format_brl(vals['novo'])}</td>
                        <td class='col-money {diff_class}'>{format_brl(vals['dif'])}</td>
                        <td></td>
                    </tr>
                """)
                total_geral_orig += vals["orig"]
                total_geral_novo += vals["novo"]

        total_dif = total_geral_novo - total_geral_orig
        linhas_html.append(f"""
            <tr class='linha-total-final'>
                <td><b>VALOR TOTAL POR EMPREGADO</b></td>
                <td class='col-money'></td>
                <td class='col-money'><b>{format_brl(total_geral_orig)}</b></td>
                <td class='col-money'><b>{format_brl(total_geral_novo)}</b></td>
                <td class='col-money'><b>{format_brl(total_dif)}</b></td>
                <td></td>
            </tr>
        """)

        # ============================================================
        # 🎨 VISUAL MODERNO – tipo painel de comparação
        # ============================================================
        html_final = f"""
        <style>
        .cmp-table {{
            width: 100%;
            border-collapse: collapse;
            font-family: 'Inter', sans-serif;
            font-size: 14px;
            background: #fdfdfd;
            box-shadow: 0 1px 3px rgba(0,0,0,0.1);
            border-radius: 8px;
            overflow: hidden;
        }}
        .cmp-table thead {{
            background: linear-gradient(90deg, #e9f1ff, #f4f9ff);
        }}
        .cmp-table th {{
            text-align: left;
            padding: 10px;
            color: #334155;
            font-weight: 600;
            border-bottom: 2px solid #dbeafe;
        }}
        .cmp-table td {{
            padding: 8px 10px;
            border-bottom: 1px solid #f1f5f9;
        }}
        .linha-modulo {{
            background: #eef2ff;
            font-weight: 700;
            color: #1e3a8a;
        }}
        .linha-sub {{ background: #f8fafc; color: #334155; font-weight: 600; }}
        .linha-total-sub {{
            background: #f5f5f5;  /* cinza claro */
            color: #374151;       /* cinza escuro */
        }}
        .linha-total-mod {{
            background: #e5e7eb;  /* cinza médio */
            color: #1f2937;       /* cinza mais escuro */
            font-weight: 700;
        }}
        .linha-resumo {{ background: #f3f4f6; font-weight: 700; color: #1f2937; border-top: 3px solid #ccc; }}
        .linha-resumo-item {{ background: #fafafa; }}
        .linha-total-final {{
            background: #d1d5db;  /* cinza mais intenso para o total geral */
            font-weight: 800;
            color: #111827;
        }}
        .diff-pos {{ color: #166534; font-weight: 600; }}
        .diff-neg {{ color: #b91c1c; font-weight: 600; }}
        .diff-zero {{ color: #475569; }}
        tr:hover td {{ background: #f9fafb; }}
        </style>

        <table class="cmp-table">
            <thead>
                <tr>
                    <th>Descrição</th>
                    <th>Percentual (%)</th>
                    <th>Valor Original</th>
                    <th>Valor Novo (CCT)</th>
                    <th>Diferença (R$)</th>
                    <th>Observação</th>
                </tr>
            </thead>
            <tbody>{''.join(linhas_html)}</tbody>
        </table>
        """

        st.components.v1.html(html_final, height=700, scrolling=True)

