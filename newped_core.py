 # backend/newped_core.py
import os
import re
import random
from collections import defaultdict
from datetime import date, datetime

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

# Constants shared (faixas, cabeçalho mtrix etc)
CABECALHO_MTRIX = "HVENDA1111852585001409"
DATA_FIXA = "20250821"

CATEGORIAS_FAIXAS = [
    (["PADARIA", "PADARIA/BAR", "HOTEL", "LOJA DE CONVENIENCIA","OUTROS",
      "ACOUGUE", "ADEGA", "ACOUGUE/MERCEARIA", "MERCEARIA/BAR"], (350, 420)),
    (["FARMACIA", "PERFUMARIA"], (850, 1100)),
    (["MERCEARIA", "HORTFRUTI"], (1700, 2200)),
    (["SUPERMERCADO", "SUPERMERCADO 5 A 9", "SUPERMERCADO 10 A 19"], (2300, 2500)),
    (["ATACADO", "HIPERMERCADO"], (2650, 2900))
]

FAIXA_QTD_POR_CAIXA = {
    24: (24, 48),
    10: (5, 10),
    20: (7, 12),
    12: (12, 20),
    48: (39, 54),
    108: (80, 115),
    36: (27, 42),
    72: (36, 144),
    6: (6, 12),
    15: (15, 22)
}

def limpar_nome_aba(nome: str) -> str:
    nome = re.sub(r'[:\\/?*\[\]]', '', str(nome))
    return nome[:31]

def obter_faixa_por_categoria(categoria: str):
    categoria = str(categoria or "").upper().strip()
    for categorias, faixa in CATEGORIAS_FAIXAS:
        if any(cat in categoria for cat in categorias):
            return faixa
    return (0, 0)

def get_quantidade_por_caixa(qtd_caixa, prioritario=False):
    try:
        qtd_caixa = int(qtd_caixa)
    except Exception:
        return random.randint(5, 15)
    min_qtd, max_qtd = FAIXA_QTD_POR_CAIXA.get(qtd_caixa, (5, 15))
    if prioritario:
        if qtd_caixa == 12:
            max_qtd = 50
        else:
            max_qtd = int(max_qtd * 1.5)
    return random.randint(min_qtd, max_qtd)

def safe_float_from_str(valor_raw):
    try:
        valor_str = re.sub(r'[^\d,.-]', '', str(valor_raw)).replace(',', '.')
        return float(valor_str)
    except Exception:
        return 0.0

def parse_produtos_prioritarios(val):
    if val is None:
        return set()
    if isinstance(val, (set, list)):
        return set(int(x) for x in val)
    if isinstance(val, str):
        parts = [p.strip() for p in val.split(",") if p.strip()]
        out = set()
        for p in parts:
            try:
                out.add(int(p))
            except:
                pass
        return out
    try:
        return {int(val)}
    except:
        return set()

def montar_caminhos_saida(output_base_dir):
    base = output_base_dir or os.getcwd()
    data_pasta = date.today().strftime("%Y%m%d")
    pasta_saida = os.path.join(base, data_pasta)
    os.makedirs(pasta_saida, exist_ok=True)
    ts = datetime.now().strftime("%H%M%S")
    arquivo_pedidos = os.path.join(pasta_saida, "PEDIDOS.xlsx")
    arquivo_mtrix = os.path.join(pasta_saida, f"VENDAMRT_{data_pasta}_{ts}.txt")
    relatorio_produtos = os.path.join(pasta_saida, "relatorio_produtos_meta.txt")
    return pasta_saida, arquivo_pedidos, arquivo_mtrix, relatorio_produtos

def carregar_dados_do_excel(caminho_excel):
    clientes = pd.read_excel(caminho_excel, sheet_name="Clientes", dtype=object)
    produtos = pd.read_excel(caminho_excel, sheet_name="Produtos", dtype=object)
    clientes.columns = clientes.columns.str.strip()
    produtos.columns = produtos.columns.str.strip()
    return clientes.sample(frac=1).reset_index(drop=True), produtos

def distribuir_meta(clientes_validos, meta_total):
    faixas = [obter_faixa_por_categoria(str(c['Categoria']).strip().upper()) for c in clientes_validos]
    valores = [float(f[0]) for f in faixas]
    folgas = [float(f[1]) - v for f, v in zip(faixas, valores)]
    diferenca = round(meta_total - sum(valores), 2)
    while round(sum(valores), 2) < meta_total:
        soma_folga = sum([f for f in folgas if f > 0])
        if soma_folga <= 0:
            break
        for i in range(len(valores)):
            if folgas[i] > 0:
                incremento = round(diferenca * (folgas[i] / soma_folga), 2)
                incremento = min(incremento, folgas[i])
                valores[i] += incremento
                folgas[i] -= incremento
        diferenca = round(meta_total - sum(valores), 2)
    ajuste_final = round(meta_total - sum(valores), 2)
    if valores:
        valores[-1] += ajuste_final
    return valores

def gerar_pedidos_workbook(clientes_validos, produtos_df, valores_ajustados, limite_pedidos, produtos_prioritarios_set, arquivo_saida):
    wb = Workbook()
    if wb.sheetnames:
        wb.remove(wb[wb.sheetnames[0]])
    bold = Font(bold=True)
    produtos_df = produtos_df.copy()
    valor_acumulado = 0.0
    indice_pedido = 1

    for i, cliente in enumerate(clientes_validos[:limite_pedidos]):
        limite_pedido = round(float(valores_ajustados[i]) if i < len(valores_ajustados) else 0.0, 2)
        cod_cliente = cliente.get('Código')
        nome_cliente = cliente.get('Cliente', 'CLIENTE_DESCONHECIDO')
        categoria_cliente = str(cliente.get('Categoria', '')).strip().upper()

        total_pedido = 0.0
        produtos_pedido = []

        produtos_disponiveis = produtos_df.copy()
        produtos_disponiveis['prioridade'] = produtos_disponiveis['Código'].apply(lambda x: x in produtos_prioritarios_set)

        prioritarios = produtos_disponiveis[produtos_disponiveis['prioridade']].sample(frac=1)
        nao_prioritarios = produtos_disponiveis[~produtos_disponiveis['prioridade']].sample(frac=1)
        produtos_disponiveis = pd.concat([prioritarios, nao_prioritarios], ignore_index=True)

        usados = set()
        for _, produto in produtos_disponiveis.iterrows():
            codigo_prod = produto.get('Código')
            if codigo_prod in usados:
                continue
            qtd_caixa = produto.get('Qntd/Caixa', 1)
            valor_unit = safe_float_from_str(produto.get('Valor (und)', 0))
            estoque_disp = int(produto.get('Estoque', 0) or 0)
            prioritario = codigo_prod in produtos_prioritarios_set
            qtd = get_quantidade_por_caixa(qtd_caixa, prioritario=prioritario)
            if estoque_disp < qtd:
                if estoque_disp <= 0:
                    continue
                qtd = int(min(qtd, estoque_disp))
            total_item = round(qtd * valor_unit, 2)

            if total_pedido + total_item <= limite_pedido or (limite_pedido - (total_pedido + total_item)) <= (0.05 * limite_pedido):
                produtos_pedido.append({
                    "COD": codigo_prod,
                    "Nome do Produto": produto.get('Produto'),
                    "Quantidade": int(qtd),
                    "Valor Unitário": round(valor_unit, 2),
                    "Valor Total (por item)": round(total_item, 2)
                })
                total_pedido = round(total_pedido + total_item, 2)
                usados.add(codigo_prod)
                idx_prod = produtos_df[produtos_df['Código'] == codigo_prod].index
                if not idx_prod.empty:
                    idx = idx_prod[0]
                    produtos_df.at[idx, 'Estoque'] = max(int(produtos_df.at[idx, 'Estoque'] or 0) - int(qtd), 0)

            if total_pedido >= limite_pedido * 0.995:
                break

        if total_pedido == 0 and not produtos_disponiveis.empty:
            fallback = produtos_disponiveis[produtos_disponiveis.get('Estoque', 0) > 0]
            if not fallback.empty:
                produto = fallback.iloc[0]
                codigo_prod = produto.get('Código')
                valor_unit = safe_float_from_str(produto.get('Valor (und)', 1))
                qtd = get_quantidade_por_caixa(produto.get('Qntd/Caixa', 1), prioritario=(codigo_prod in produtos_prioritarios_set))
                qtd = int(min(qtd, produto.get('Estoque', qtd)))
                total_item = round(qtd * valor_unit, 2)
                produtos_pedido.append({
                    "COD": codigo_prod,
                    "Nome do Produto": produto.get('Produto'),
                    "Quantidade": int(qtd),
                    "Valor Unitário": round(valor_unit, 2),
                    "Valor Total (por item)": round(total_item, 2)
                })
                total_pedido = round(total_pedido + total_item, 2)
                idx_prod = produtos_df[produtos_df['Código'] == codigo_prod].index
                if not idx_prod.empty:
                    idx = idx_prod[0]
                    produtos_df.at[idx, 'Estoque'] = max(int(produtos_df.at[idx, 'Estoque'] or 0) - int(qtd), 0)

        if total_pedido > 0 and total_pedido < limite_pedido:
            diferenca = round(limite_pedido - total_pedido, 2)
            if produtos_pedido:
                ultimo = produtos_pedido[-1]
                valor_total_novo = round(ultimo["Valor Total (por item)"] + diferenca, 2)
                try:
                    novo_val_unit = round(valor_total_novo / ultimo["Quantidade"], 2)
                except Exception:
                    novo_val_unit = round(valor_total_novo, 2)
                ultimo["Valor Total (por item)"] = valor_total_novo
                ultimo["Valor Unitário"] = novo_val_unit
                total_pedido = round(total_pedido + diferenca, 2)
            else:
                produtos_pedido.append({
                    "COD": 999999,
                    "Nome do Produto": "AJUSTE_META",
                    "Quantidade": 1,
                    "Valor Unitário": round(diferenca, 2),
                    "Valor Total (por item)": round(diferenca, 2)
                })
                total_pedido = round(total_pedido + diferenca, 2)

        if total_pedido > limite_pedido:
            excesso = round(total_pedido - limite_pedido, 2)
            if produtos_pedido:
                ultimo = produtos_pedido[-1]
                ultimo["Valor Total (por item)"] = round(max(0.0, ultimo["Valor Total (por item)"] - excesso), 2)
                try:
                    ultimo["Valor Unitário"] = round(ultimo["Valor Total (por item)"] / ultimo["Quantidade"], 2)
                except Exception:
                    pass
                total_pedido = round(total_pedido - excesso, 2)

        if total_pedido == 0:
            continue

        nome_aba = limpar_nome_aba(f"{str(indice_pedido).zfill(3)} - {nome_cliente}")
        aba = wb.create_sheet(title=nome_aba)
        aba.append(["Cliente:", nome_cliente, "", "COD:", cod_cliente])
        aba["B1"].font = bold
        aba["E1"].font = bold
        aba.append(["Categoria:", categoria_cliente])
        aba["B2"].font = bold
        aba.append([])
        cabecalho = ["COD", "Nome do Produto", "Quantidade", "Valor Unitário", "Valor Total (por item)"]
        aba.append(cabecalho)
        for col in range(1, len(cabecalho) + 1):
            aba.cell(row=4, column=col).font = bold
        for item in produtos_pedido:
            aba.append([item["COD"], item["Nome do Produto"], item["Quantidade"],
                        item["Valor Unitário"], item["Valor Total (por item)"]])
        aba.append([])
        aba.append(["VALOR TOTAL", "", "", "", round(total_pedido, 2)])
        last_row = aba.max_row
        for col in range(1, 6):
            aba.cell(row=last_row, column=col).font = bold

        valor_acumulado += round(total_pedido, 2)
        indice_pedido += 1

    os.makedirs(os.path.dirname(arquivo_saida), exist_ok=True)
    wb.save(arquivo_saida)
    return indice_pedido - 1, valor_acumulado

def gerar_relatorio_produtos(arquivo_pedidos, arquivo_saida_txt):
    total_vendido = defaultdict(int)
    pedidos_por_produto = defaultdict(set)
    wb_pedidos = load_workbook(arquivo_pedidos)
    for sheet_name in wb_pedidos.sheetnames:
        sheet = wb_pedidos[sheet_name]
        pedido_id = sheet_name
        row_idx = 5
        while sheet.cell(row=row_idx, column=1).value is not None:
            cod_produto = sheet.cell(row=row_idx, column=1).value
            quantidade = sheet.cell(row=row_idx, column=3).value
            if cod_produto and quantidade:
                try:
                    total_vendido[int(cod_produto)] += int(quantidade)
                except Exception:
                    total_vendido[str(cod_produto)] += int(quantidade)
                pedidos_por_produto[cod_produto].add(pedido_id)
            row_idx += 1
    os.makedirs(os.path.dirname(arquivo_saida_txt), exist_ok=True)
    with open(arquivo_saida_txt, 'w', encoding='utf-8') as f:
        f.write("CODIGO_PRODUTO|QTD_TOTAL_VENDIDA|QTD_PEDIDOS\n")
        for cod in sorted(total_vendido.keys(), key=lambda x: str(x)):
            f.write(f"{cod}|{total_vendido[cod]}|{len(pedidos_por_produto[cod])}\n")
    return len(total_vendido)

def formatar_linha_mtrix(chave_documento, numero_documento, ean, quantidade, valor_unitario, lote, codigo_vendedor, codigo_final="0001"):
    try:
        quantidade_fmt = str(int(quantidade)).zfill(15)
    except:
        quantidade_fmt = str(0).zfill(15)
    try:
        valor_unitario_fmt = f"{float(valor_unitario):011.2f}"
    except:
        valor_unitario_fmt = f"{0:011.2f}"
    try:
        codigo_vendedor_fmt = str(int(codigo_vendedor)).zfill(3)
    except:
        codigo_vendedor_fmt = "000"
    chave_documento_fmt = str(chave_documento).ljust(30)
    numero_documento_fmt = str(numero_documento).ljust(15)
    ean_fmt = str(ean).ljust(13)
    campo_qtd_valor = f"{quantidade_fmt}.{valor_unitario_fmt}{codigo_vendedor_fmt}"
    lote_fmt = str(lote).ljust(20)
    codigo_final_fmt = str(codigo_final).ljust(4)
    return f"{chave_documento_fmt}{' '*4}{numero_documento_fmt}{' '*13}{ean_fmt} {campo_qtd_valor}{' '*27}{lote_fmt}{' '*27}{codigo_final_fmt}"

def gerar_mtrix(arquivo_pedidos, arquivo_excel, arquivo_mtrix, numero_nota_inicial):
    clientes_mtrix = pd.read_excel(arquivo_excel, sheet_name='Clientes', dtype=object)
    produtos_mtrix = pd.read_excel(arquivo_excel, sheet_name='Produtos', dtype=object)
    wb_pedidos = load_workbook(arquivo_pedidos)
    mtrix_lines = [CABECALHO_MTRIX]
    contador_notas = numero_nota_inicial
    for sheet_name in wb_pedidos.sheetnames:
        sheet = wb_pedidos[sheet_name]
        cod_cliente = sheet['E1'].value
        cliente_info = clientes_mtrix[clientes_mtrix['Código'] == cod_cliente]
        if cliente_info.empty:
            contador_notas += 1
            continue
        cnpj = cliente_info['CNPJ'].values[0]
        codigo_vendedor = cliente_info.get('Código Vendedor', pd.Series(["000"])).values[0]
        row_idx = 5
        while sheet.cell(row=row_idx, column=1).value:
            cod_produto = sheet.cell(row=row_idx, column=1).value
            quantidade = sheet.cell(row=row_idx, column=3).value
            valor_unitario = sheet.cell(row=row_idx, column=4).value
            produto_info = produtos_mtrix[produtos_mtrix['Código'] == cod_produto]
            if produto_info.empty:
                row_idx += 1
                continue
            ean = produto_info['EAN'].values[0]
            lote = f"N{str(cod_produto).zfill(5)}-000001"
            chave_documento = f"D45143101000150{cnpj}"
            numero_documento = f"{DATA_FIXA}{contador_notas}"
            linha_mtrix = formatar_linha_mtrix(
                chave_documento,
                numero_documento,
                ean,
                quantidade,
                valor_unitario,
                lote,
                codigo_vendedor
            )
            mtrix_lines.append(linha_mtrix)
            row_idx += 1
        contador_notas += 1
    os.makedirs(os.path.dirname(arquivo_mtrix), exist_ok=True)
    with open(arquivo_mtrix, 'w', encoding='utf-8') as f:
        for linha in mtrix_lines:
            f.write(linha + '\n')
    return len(mtrix_lines) - 1

# função principal que o backend usa
def run_newped_from_uploaded_excel(
    caminho_excel,
    output_base_dir=None,
    meta_total=29058.27,
    limite_pedidos=20,
    numero_nota_inicial=165610,
    produtos_prioritarios_input=None
):
    produtos_prioritarios_set = parse_produtos_prioritarios(produtos_prioritarios_input)
    pasta_saida, arquivo_pedidos, arquivo_mtrix, relatorio_produtos = montar_caminhos_saida(output_base_dir)

    # carregar dados do excel enviado
    clientes_df, produtos_df = carregar_dados_do_excel(caminho_excel)

    clientes_validos = []
    for _, cliente in clientes_df.iterrows():
        faixa = obter_faixa_por_categoria(cliente.get('Categoria', ''))
        if faixa != (0, 0):
            clientes_validos.append(cliente)
    clientes_validos = clientes_validos[:limite_pedidos]
    if not clientes_validos:
        raise ValueError("Nenhum cliente válido encontrado nas planilhas.")

    valores_ajustados = distribuir_meta(clientes_validos, meta_total)

    num_pedidos, valor_total = gerar_pedidos_workbook(clientes_validos, produtos_df, valores_ajustados, limite_pedidos, produtos_prioritarios_set, arquivo_pedidos)

    produtos_contados = gerar_relatorio_produtos(arquivo_pedidos, relatorio_produtos)

    linhas_mtrix = gerar_mtrix(arquivo_pedidos, caminho_excel, arquivo_mtrix, numero_nota_inicial)

    return {
        "pasta_saida": pasta_saida,
        "arquivo_pedidos": arquivo_pedidos,
        "arquivo_mtrix": arquivo_mtrix,
        "relatorio": relatorio_produtos,
        "num_pedidos": num_pedidos,
        "valor_total": valor_total,
        "linhas_mtrix": linhas_mtrix,
        "produtos_contados": produtos_contados
    }
