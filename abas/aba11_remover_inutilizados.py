"""
Aba 11 - Remover áreas e cargos inutilizados (Controle).

Área ou cargo inutilizado é aquele que NUNCA foi vinculado a nenhum funcionário: o código
não aparece em nenhum vínculo de área/cargo de funcionário, nem atual nem antigo.
A ferramenta NÃO apaga nada no Controle: gera os arquivos de importação com delete = 1,
que você confere e sobe na ordem indicada.

Cargos (ordem de remoção):
  1. Registros de cargo:   position_code, start, end, id, delete
  2. Instâncias de cargo:  code, name, id, delete

Áreas (ordem de remoção):
  1. Hierarquia de área:   area_code, parent_code, start, end, id, delete
     (só quando a área inutilizada está em alguma hierarquia)
  2. Registros de área:    area_code, start, end, id, delete
  3. Instâncias de área:   code, name, id, delete

Uma área inutilizada que é ÁREA PAI de uma área que continua existindo não é removida,
para não deixar essa área sem pai; ela aparece numa lista à parte.
Datas sempre no formato AAAA-MM-DD.
"""

import pandas as pd
import streamlit as st

import functions
from functions import *

MIME_EXCEL = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
OP_AREAS, OP_CARGOS, OP_AMBOS = ("Remover somente áreas inutilizadas", "Remover somente cargos inutilizados",
                                 "Remover áreas e cargos inutilizados")

# Funções da API do Controle (pacote mindsight_api_requests).
FUNCOES = {
    'areas': ['get_controle_areas_api'],
    'registros_area': ['get_controle_area_records_api'],
    'hierarquia': ['get_controle_parent_areas_api'],
    'areas_func': ['get_controle_employee_areas_api'],
    'cargos': ['get_controle_positions_api'],
    'registros_cargo': ['get_controle_position_records_api'],
    'cargos_func': ['get_controle_employee_positions_api'],
}
DESCRICOES = {
    'areas': "as instâncias de área do Controle",
    'registros_area': "os registros de área do Controle",
    'hierarquia': "a hierarquia de áreas do Controle",
    'areas_func': "as áreas dos funcionários do Controle",
    'cargos': "as instâncias de cargo do Controle",
    'registros_cargo': "os registros de cargo do Controle",
    'cargos_func': "os cargos dos funcionários do Controle",
}
BASES_AREAS = ['areas', 'registros_area', 'hierarquia', 'areas_func']
BASES_CARGOS = ['cargos', 'registros_cargo', 'cargos_func']


# =============================================================================
# FUNÇÕES DE APOIO
# =============================================================================
def _codigo(valor):
    """Código/id como texto (ex.: 40.0 -> '40'; vazio -> '')."""
    if valor is None or (not isinstance(valor, str) and pd.isna(valor)):
        return ''
    texto = str(valor).strip()
    if texto.endswith('.0') and texto[:-2].isdigit():
        texto = texto[:-2]
    return '' if texto.lower() in ('nan', 'none', 'nat', 'null') else texto


def _chave(valor):
    """Código padronizado para comparação (sem diferenciar maiúsculas e espaços nas pontas)."""
    return _codigo(valor).upper()


def _data(valor):
    """Data no formato AAAA-MM-DD ('' se vazia)."""
    if _codigo(valor) == '':
        return ''
    d = pd.to_datetime(valor, errors='coerce')
    return '' if pd.isna(d) else d.strftime('%Y-%m-%d')


def _col(df, opcoes):
    """Primeira coluna da lista que existe no DataFrame (ou None)."""
    return next((c for c in opcoes if c in df.columns), None)


def _funcao(chave):
    """Acha a função da API pelo nome (o primeiro nome da lista que existir)."""
    for nome in FUNCOES[chave]:
        f = getattr(functions, nome, None) or globals().get(nome)
        if callable(f):
            return f
    raise ErroAPI(f"Não encontrei a função para buscar {DESCRICOES[chave]} (procurei: "
                  f"{', '.join(FUNCOES[chave])}). Confira o nome da função no pacote mindsight_api_requests.")


def _buscar(tenant, token, chaves, bar):
    dados = {}
    for i, chave in enumerate(chaves):
        bar.progress(5 + int(80 * i / len(chaves)), text=f"Obtendo {DESCRICOES[chave].split(' ', 1)[1]}...")
        df = chamar_api(DESCRICOES[chave], _funcao(chave), tenant, token)
        dados[chave] = df.copy() if isinstance(df, pd.DataFrame) else pd.DataFrame()
    return dados


def _exigir(df, colunas, descricao):
    faltando = [c for c in colunas if c not in df.columns]
    if faltando:
        raise ErroAPI(f"A resposta da API para {descricao} veio sem as colunas: {', '.join(faltando)}.")


def _linhas_delete(df, colunas):
    """Monta o arquivo de remoção: as colunas pedidas (datas em AAAA-MM-DD) + delete = 1."""
    if df.empty:
        return pd.DataFrame(columns=colunas + ['delete'])
    out = pd.DataFrame(index=df.index)
    for c in colunas:
        if c in ('start', 'end'):
            out[c] = df[c].map(_data) if c in df.columns else ''
        else:
            out[c] = df[c].map(_codigo) if c in df.columns else ''
    out['delete'] = 1
    return out.reset_index(drop=True)


def _com_nomes(df, nomes, colunas):
    """Cópia para conferência com o nome ao lado de cada código. colunas: {coluna_codigo: titulo_nome}."""
    out = df.copy()
    for col, titulo in colunas.items():
        if col in out.columns:
            out.insert(out.columns.get_loc(col) + 1, titulo, out[col].map(lambda c: nomes.get(_chave(c), '')))
    return out


# =============================================================================
# CÁLCULO
# =============================================================================
def calcular_cargos(dados):
    """Cargos que nunca foram vinculados a nenhum funcionário e os arquivos para removê-los."""
    cargos, regs, func = dados['cargos'], dados['registros_cargo'], dados['cargos_func']
    _exigir(cargos, ['id', 'code', 'name'], DESCRICOES['cargos'])
    col_func = _col(func, ['position_code', 'code', 'position'])
    if func.empty:
        usados = set()
    elif not col_func:
        raise ErroAPI(f"A resposta da API para {DESCRICOES['cargos_func']} veio sem a coluna position_code.")
    else:
        usados = {_chave(c) for c in func[col_func] if _chave(c)}

    cargos = cargos.copy()
    cargos['_k'] = cargos['code'].map(_chave)
    inutil = cargos[(cargos['_k'] != '') & ~cargos['_k'].isin(usados)]
    codigos = set(inutil['_k'])

    col_reg = _col(regs, ['position_code', 'code', 'position'])
    regs_rem = regs[regs[col_reg].map(_chave).isin(codigos)].copy() if col_reg and not regs.empty else pd.DataFrame()
    if col_reg and col_reg != 'position_code' and not regs_rem.empty:
        regs_rem['position_code'] = regs_rem[col_reg]

    arq_regs = _linhas_delete(regs_rem, ['position_code', 'start', 'end', 'id'])
    nome_cargo = dict(zip(cargos['_k'], cargos['name'].map(_codigo)))
    return {
        'Cargos - 1. Registros': arq_regs,
        'Cargos - 2. Instâncias': _linhas_delete(inutil, ['code', 'name', 'id']),
        '_conf': {'Cargos - 1. Registros': _com_nomes(arq_regs, nome_cargo, {'position_code': 'position_name'})},
        '_total': len(cargos), '_inutil': len(inutil),
    }


def calcular_areas(dados):
    """Áreas que nunca foram vinculadas a nenhum funcionário e os arquivos para removê-las."""
    areas, regs, hier, func = dados['areas'], dados['registros_area'], dados['hierarquia'], dados['areas_func']
    _exigir(areas, ['id', 'code', 'name'], DESCRICOES['areas'])
    if func.empty:
        usadas = set()
    else:
        _exigir(func, ['area_code'], DESCRICOES['areas_func'])
        usadas = {_chave(c) for c in func['area_code'] if _chave(c)}

    areas = areas.copy()
    areas['_k'] = areas['code'].map(_chave)
    remover = set(areas.loc[(areas['_k'] != '') & ~areas['_k'].isin(usadas), '_k'])

    # Hierarquia: área -> área pai
    tem_hier = not hier.empty and {'area_code', 'parent_code'}.issubset(hier.columns)
    if tem_hier:
        hier = hier.copy()
        hier['_k'] = hier['area_code'].map(_chave)
        hier['_pai'] = hier['parent_code'].map(_chave)

    # Uma área inutilizada que é pai de uma área que fica não pode sair (a filha ficaria sem pai)
    mantidas = {}
    if tem_hier:
        mudou = True
        while mudou:
            mudou = False
            filhas_que_ficam = hier[(hier['_pai'].isin(remover)) & ~hier['_k'].isin(remover)]
            for pai, filha in zip(filhas_que_ficam['_pai'], filhas_que_ficam['_k']):
                if pai in remover:
                    remover.discard(pai)
                    mantidas.setdefault(pai, filha)
                    mudou = True

    inutil = areas[areas['_k'].isin(remover)]
    hier_rem = hier[hier['_k'].isin(remover)] if tem_hier else pd.DataFrame()
    regs_rem = (regs[regs['area_code'].map(_chave).isin(remover)]
                if not regs.empty and 'area_code' in regs.columns else pd.DataFrame())

    nome_area = dict(zip(areas['_k'], areas['name']))
    df_mantidas = pd.DataFrame(
        [{'Código': k, 'Área': nome_area.get(k, ''), 'É área pai de (exemplo)': f"{f} - {nome_area.get(f, '')}"}
         for k, f in sorted(mantidas.items())],
        columns=['Código', 'Área', 'É área pai de (exemplo)'])

    arq_hier = _linhas_delete(hier_rem, ['area_code', 'parent_code', 'start', 'end', 'id'])
    arq_regs = _linhas_delete(regs_rem, ['area_code', 'start', 'end', 'id'])
    nomes = {k: _codigo(v) for k, v in nome_area.items()}
    return {
        'Áreas - 1. Hierarquia': arq_hier,
        'Áreas - 2. Registros': arq_regs,
        'Áreas - 3. Instâncias': _linhas_delete(inutil, ['code', 'name', 'id']),
        '_conf': {'Áreas - 1. Hierarquia': _com_nomes(arq_hier, nomes, {'area_code': 'area_name',
                                                                        'parent_code': 'parent_name'}),
                  'Áreas - 2. Registros': _com_nomes(arq_regs, nomes, {'area_code': 'area_name'})},
        '_mantidas': df_mantidas, '_total': len(areas), '_inutil': len(inutil),
    }


# =============================================================================
# TELA
# =============================================================================
def render_aba11():
    st.header("Remover Áreas e Cargos Inutilizados")
    st.info(
        "💡 **O que é inutilizado?** Área ou cargo que **nunca** foi vinculado a nenhum funcionário: o código "
        "não aparece em nenhum vínculo de área/cargo de funcionário, nem atual nem antigo.\n\n"
        "📄 **O que é gerado:** arquivos de importação para o Controle com a coluna `delete = 1`. A ferramenta "
        "não apaga nada sozinha: confira e suba **na ordem**:\n"
        "- **Cargos:** 1. registros de cargo → 2. instâncias de cargo;\n"
        "- **Áreas:** 1. hierarquia de área (quando a área está em uma) → 2. registros de área → "
        "3. instâncias de área.\n\n"
        "⚠️ Uma área inutilizada que é **área pai** de uma área que continua existindo **não** é removida, "
        "para não deixar a outra área sem pai. Ela aparece numa lista à parte."
    )

    st.markdown("### 🔑 Credenciais de Acesso")
    c1, c2, _ = st.columns(3)
    tenant = c1.text_input("Tenant do Cliente", key="tenant_t11", placeholder="Ex: empresa123")
    token = c2.text_input("Token do Controle", key="token_controle_t11")

    opcao = st.radio("O que remover?", [OP_AREAS, OP_CARGOS, OP_AMBOS], index=2, key="opcao_t11")

    if st.button("Processar", key="btn_t11"):
        if not tenant or not token:
            st.error("Preencha o Tenant e o Token do Controle.")
        else:
            bar = st.progress(0, text="Iniciando...")
            try:
                fazer_areas, fazer_cargos = opcao in (OP_AREAS, OP_AMBOS), opcao in (OP_CARGOS, OP_AMBOS)
                chaves = (BASES_AREAS if fazer_areas else []) + (BASES_CARGOS if fazer_cargos else [])
                dados = _buscar(tenant.strip(), token.strip(), chaves, bar)
                bar.progress(90, text="Procurando áreas e cargos inutilizados...")
                res = {}
                if fazer_areas:
                    res['areas'] = calcular_areas(dados)
                if fazer_cargos:
                    res['cargos'] = calcular_cargos(dados)
                st.session_state.t11_resultado = res
                st.session_state.t11_tenant = tenant.strip()
                st.session_state.t11_processed = True
                bar.empty()
            except ErroAPI as e:
                bar.empty()
                st.session_state.t11_processed = False
                st.error(f"❌ Falha na comunicação com a API. {e}")
            except Exception as e:
                bar.empty()
                st.session_state.t11_processed = False
                st.error(f"Ocorreu um erro: {e}")

    if not st.session_state.get('t11_processed'):
        return
    res, tenant = st.session_state.t11_resultado, st.session_state.t11_tenant

    st.write("---")
    resumo = []
    if 'areas' in res:
        resumo += [('Áreas cadastradas', res['areas']['_total']),
                   ('Áreas inutilizadas a remover', res['areas']['_inutil']),
                   ('Áreas inutilizadas mantidas (são área pai)', len(res['areas']['_mantidas']))]
    if 'cargos' in res:
        resumo += [('Cargos cadastrados', res['cargos']['_total']),
                   ('Cargos inutilizados a remover', res['cargos']['_inutil'])]
    st.subheader("Resumo")
    st.dataframe(pd.DataFrame(resumo, columns=['Item', 'Quantidade']), hide_index=True, width='stretch')

    planilhas = {}
    for bloco, titulo in [('cargos', "💼 Cargos"), ('areas', "🏢 Áreas")]:
        if bloco not in res:
            continue
        st.subheader(titulo)
        arquivos = {k: v for k, v in res[bloco].items() if not k.startswith('_')}
        if res[bloco]['_inutil'] == 0:
            st.success(f"Nenhum{'a área' if bloco == 'areas' else ' cargo'} inutilizad{'a' if bloco == 'areas' else 'o'}.")
        else:
            st.caption("Suba os arquivos na ordem dos números.")
            colunas = st.columns(len(arquivos))
            for col, (nome, df) in zip(colunas, arquivos.items()):
                with col:
                    st.markdown(f"**{nome.split(' - ', 1)[1]}** ({len(df)})")
                    if df.empty:
                        st.caption("Nada para subir.")
                    else:
                        st.download_button("📥 Baixar (CSV)", data=df.to_csv(index=False, sep=',', encoding='utf-8-sig'),
                                           file_name=f"{tenant}_remover_{nome.lower().replace(' - ', '_').replace('. ', '_').replace(' ', '_')}.csv",
                                           mime="text/csv", key=f"down_t11_{nome}", on_click="ignore")
            with st.expander(f"👁️ Ver {titulo[2:].lower()} que serão removid{'a' if bloco == 'areas' else 'o'}s"):
                st.dataframe(arquivos[[k for k in arquivos if 'Instâncias' in k][0]], hide_index=True, width='stretch')
            # No Excel de conferência os registros e a hierarquia vão com o nome ao lado do código
            conf = res[bloco].get('_conf', {})
            planilhas.update({k: conf.get(k, v) for k, v in arquivos.items() if not v.empty})
        if bloco == 'areas' and not res['areas']['_mantidas'].empty:
            with st.expander(f"⚠️ Áreas inutilizadas mantidas por serem área pai ({len(res['areas']['_mantidas'])})"):
                st.dataframe(res['areas']['_mantidas'], hide_index=True, width='stretch')
            planilhas['Áreas mantidas (são pai)'] = res['areas']['_mantidas']

    if planilhas:
        st.download_button("📥 Baixar tudo para conferência (Excel)", data=gerar_excel_multi_abas(planilhas),
                           file_name=f"{tenant}_remover_inutilizados.xlsx", mime=MIME_EXCEL, key="down_t11_excel",
                           on_click="ignore")
