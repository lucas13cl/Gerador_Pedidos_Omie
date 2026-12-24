import io
import re
import unicodedata
import zipfile
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path

import openpyxl
import pandas as pd

LIMIAR_SIMILARIDADE_NOME = 0.35

REGRAS_PADRAO = {
    "CATEGORIA": "Clientes - Venda de Mercadoria Fabricadas",
    "CONTA_CORRENTE": "Omie.CASH",
    "LOCAL_ESTOQUE": "PADRAO",
    "CENARIO_FISCAL": "Padrão",
}

LOCAL_ESTOQUE_EF_CXS = "03"
LOCAL_ESTOQUE_EF_UNID = "04"


def normalizar_texto(texto) -> str:
    if texto is None or pd.isna(texto):
        return ""
    return " ".join(str(texto).strip().upper().split())


def normalizar_descricao(texto) -> str:
    if texto is None or pd.isna(texto):
        return ""
    s = unicodedata.normalize("NFKD", str(texto)).encode("ASCII", "ignore").decode("ASCII")
    s = s.upper()
    s = re.sub(
        r"\b(\d+(?:[.,]\d+)?\s*(?:G|GR|KG|ML|L|UN|UND|UNID|UNIDADES|CX|PCT))\b",
        " ",
        s,
    )
    s = re.sub(
        r"\b(CAIXA|PACOTE|PACK|POTE|BALDE|SACHE|COM|DE|DA|DO|X|C/|REF)\b",
        " ",
        s,
    )
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    return " ".join(s.split())


def calcular_similaridade_nome(desc_pedido: str, desc_base: str) -> float:
    a = normalizar_descricao(desc_pedido)
    b = normalizar_descricao(desc_base)
    if not a or not b:
        return 1.0
    tokens_a = set(a.split())
    tokens_b = set(b.split())
    if not tokens_a or not tokens_b:
        return SequenceMatcher(None, a, b).ratio()
    sobreposicao = len(tokens_a & tokens_b) / min(len(tokens_a), len(tokens_b))
    sequencia = SequenceMatcher(None, a, b).ratio()
    return max(sobreposicao, sequencia)


def definir_local_estoque(
    local_planilha: str,
    tipo_prod: str,
    empresa: str,
    descricao: str,
    padrao_regras: str,
) -> str:
    local_limpo = str(local_planilha or "").strip()
    if local_limpo and local_limpo.lower() not in {"nan", "none", "nat"}:
        return local_limpo

    if normalizar_texto(tipo_prod) == "GELADOS" and normalizar_texto(empresa) == "EUROFOODS":
        desc_upper = normalizar_texto(descricao)
        if re.search(r"\b0?1\s*(?:UNID|UND|UN)\b$", desc_upper):
            return LOCAL_ESTOQUE_EF_UNID
        return LOCAL_ESTOQUE_EF_CXS

    return padrao_regras


def limpar_parcela_texto(texto) -> str:
    if texto is None or pd.isna(texto):
        return ""
    s = " ".join(str(texto).strip().split())
    if not s or s.lower() in {"nan", "none", "nat"}:
        return ""
    s = re.sub(r"\b(dias)\s+\1\b", r"\1", s, flags=re.IGNORECASE)
    return s.strip()


def limpar_codigo(val):
    if val is None or pd.isna(val):
        return None
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s if s else None


def normalizar_chave(val):
    s = limpar_codigo(val)
    if not s:
        return None
    s_sem_zero = s.lstrip("0")
    return s_sem_zero if s_sem_zero else "0"


def separar_codigos(val) -> list[str]:
    if val is None or pd.isna(val):
        return []
    partes = []
    for pedaco in str(val).split(";"):
        ch = normalizar_chave(pedaco)
        if ch and ch not in partes:
            partes.append(ch)
    return partes


def resolver_parcela(valor_total: float, info_loja: dict, tipo_carga: str, faixas: list) -> str:
    especifica = (
        info_loja.get("parcela_secos")
        if tipo_carga == "SECOS"
        else info_loja.get("parcela_gelados")
    )
    if especifica:
        return especifica

    for v_min, v_max, parc in faixas:
        if v_min <= valor_total <= v_max:
            return parc

    return "Para 40 dias" if valor_total < 1000.0 else "40/47"


def identificar_loja(nome_ficheiro: str, alias_to_loja: dict) -> str | None:
    nome_upper = normalizar_texto(Path(nome_ficheiro).stem)
    for alias in sorted(alias_to_loja.keys(), key=len, reverse=True):
        if alias in nome_upper:
            return alias_to_loja[alias]
    return None


def carregar_base_consolidada(caminho_base: Path) -> dict:
    if not caminho_base.exists():
        raise FileNotFoundError(f"Base consolidada não encontrada em: {caminho_base}")

    df_regras = pd.read_excel(caminho_base, sheet_name="REGRAS_OMIE", dtype=str)
    regras = dict(REGRAS_PADRAO)
    for _, r in df_regras.iterrows():
        chave = normalizar_texto(r.get("chave"))
        valor = str(r.get("valor") or "").strip()
        if chave and valor:
            regras[chave] = valor

    df_faixas = pd.read_excel(caminho_base, sheet_name="FAIXAS_PARCELA")
    faixas = []
    for _, r in df_faixas.iterrows():
        v_min = pd.to_numeric(r.get("valor_min"), errors="coerce")
        v_max = pd.to_numeric(r.get("valor_max"), errors="coerce")
        parc = limpar_parcela_texto(r.get("parcela_omie"))
        if pd.notna(v_min) and pd.notna(v_max) and parc:
            faixas.append((float(v_min), float(v_max), parc))

    df_lojas = pd.read_excel(caminho_base, sheet_name="LOJAS", dtype=str)
    lojas = {}
    alias_to_loja = {}

    for _, r in df_lojas.iterrows():
        status_loja = normalizar_texto(r.get("status") or "ATIVA")
        if status_loja == "INATIVA":
            continue

        loja_padrao = normalizar_texto(r.get("loja_padrao"))
        if not loja_padrao:
            continue

        sistema_cod = normalizar_texto(r.get("sistema_codigo") or "")
        if not sistema_cod and "BOLERIA" in normalizar_texto(r.get("aliases") or ""):
            sistema_cod = "BOLERIA"
        if not sistema_cod:
            sistema_cod = "PADRAO"

        info = {
            "loja_padrao": loja_padrao,
            "cnpj": str(r.get("cnpj") or "").strip(),
            "cod_cliente": str(r.get("cod_cliente") or "").strip(),
            "rota_secos": normalizar_texto(r.get("rota_secos") or "SEM ROTA"),
            "rota_gelados": normalizar_texto(r.get("rota_gelados") or "SEM ROTA"),
            "parcela_secos": limpar_parcela_texto(r.get("parcela_secos")),
            "parcela_gelados": limpar_parcela_texto(r.get("parcela_gelados")),
            "sistema_codigo": sistema_cod,
        }
        lojas[loja_padrao] = info

        nomes_busca = [loja_padrao]
        for al in str(r.get("aliases") or "").split(";"):
            al_norm = normalizar_texto(al)
            if al_norm and al_norm not in nomes_busca:
                nomes_busca.append(al_norm)

        for termo in nomes_busca:
            alias_to_loja[termo] = loja_padrao

    df_prod = pd.read_excel(caminho_base, sheet_name="PRODUTOS", dtype=str)
    df_prod["status_norm"] = df_prod["status_omie"].fillna("ATIVO").apply(normalizar_texto)
    df_ativos = df_prod[df_prod["status_norm"] == "ATIVO"].copy()

    local_padrao_geral = regras.get("LOCAL_ESTOQUE", REGRAS_PADRAO["LOCAL_ESTOQUE"])

    indice_produtos_padrao = {}
    indice_produtos_boleria = {}

    for _, r in df_ativos.iterrows():
        cod_omie = limpar_codigo(r.get("cod_omie"))
        if not cod_omie:
            continue

        tipo_prod = normalizar_texto(r.get("tipo") or "SECOS")
        empresa_prod = normalizar_texto(r.get("empresa") or "EUROBRASIL")
        preco_num = pd.to_numeric(r.get("preco_venda"), errors="coerce")
        preco = float(preco_num) if pd.notna(preco_num) else 0.0
        desc = str(r.get("descricao") or "").strip()
        local_est = definir_local_estoque(
            r.get("local_estoque"), tipo_prod, empresa_prod, desc, local_padrao_geral
        )

        item_dict = {
            "cod_omie": cod_omie,
            "cod_euro_base": normalizar_chave(r.get("cod_euro_base")) or normalizar_chave(cod_omie),
            "descricao": desc,
            "tipo": tipo_prod,
            "empresa": empresa_prod,
            "preco_venda": preco,
            "local_estoque": local_est,
        }

        chaves_padrao = set(separar_codigos(r.get("cod_linx")))
        chaves_padrao.update(separar_codigos(r.get("cod_degust")))
        euro_base = normalizar_chave(r.get("cod_euro_base"))
        if euro_base:
            chaves_padrao.add(euro_base)

        for ch in chaves_padrao:
            indice_produtos_padrao.setdefault(ch, []).append(item_dict)

        chaves_boleria = set(separar_codigos(r.get("cod_boleria")))
        for ch in chaves_boleria:
            indice_produtos_boleria.setdefault(ch, []).append(item_dict)

    return {
        "regras": regras,
        "faixas": faixas,
        "lojas": lojas,
        "alias_to_loja": alias_to_loja,
        "indice_padrao": indice_produtos_padrao,
        "indice_boleria": indice_produtos_boleria,
        "total_produtos_ativos": len(df_ativos),
    }


def gerar_bytes_omie(
    caminho_template: Path,
    info_loja: dict,
    tipo_carga: str,
    empresa_destino: str,
    regras: dict,
    faixas: list,
    itens: list[dict],
    data_faturamento: str,
) -> bytes:
    if not caminho_template.exists():
        raise FileNotFoundError(f"Template do Omie não encontrado em: {caminho_template}")

    wb = openpyxl.load_workbook(caminho_template)
    ws = wb["Omie_Pedido_Venda"]

    total_pedido = sum(i["quantidade"] * i["preco"] for i in itens)
    parcela = resolver_parcela(total_pedido, info_loja, tipo_carga, faixas)
    rota = info_loja.get("rota_secos") if tipo_carga == "SECOS" else info_loja.get("rota_gelados")

    ws["D7"] = str(info_loja.get("cnpj") or "")[:60]
    ws["E7"] = data_faturamento
    ws["F7"] = regras.get("CATEGORIA", REGRAS_PADRAO["CATEGORIA"])[:70]
    ws["G7"] = parcela
    ws["J7"] = regras.get("CONTA_CORRENTE", REGRAS_PADRAO["CONTA_CORRENTE"])[:40]
    ws["N7"] = (
        f"Loja: {info_loja['loja_padrao']} | {tipo_carga} ({empresa_destino}) | "
        f"Rota: {rota} | Total: R$ {total_pedido:.2f}"
    )[:100]
    ws["D12"] = regras.get("CENARIO_FISCAL", REGRAS_PADRAO["CENARIO_FISCAL"])

    local_estoque_padrao = regras.get("LOCAL_ESTOQUE", REGRAS_PADRAO["LOCAL_ESTOQUE"])

    for idx, item in enumerate(itens):
        linha = 22 + idx
        if linha > 521:
            raise ValueError(f"Limite de 500 itens excedido na loja {info_loja['loja_padrao']}")
        ws[f"D{linha}"] = str(item["codigo_omie"])[:100]
        ws[f"E{linha}"] = str(item.get("local_estoque") or local_estoque_padrao)[:250]
        ws[f"F{linha}"] = round(float(item["quantidade"]), 4)
        ws[f"G{linha}"] = round(float(item["preco"]), 6)
        ws[f"H{linha}"] = 0.0

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def processar_lote_pedidos(
    arquivos_enviados: list,
    base_dados: dict,
    caminho_template: Path,
    data_faturamento: str | None = None,
    limiar_similaridade: float = LIMIAR_SIMILARIDADE_NOME,
) -> tuple[list[dict], list[dict]]:
    if not data_faturamento:
        data_faturamento = datetime.now().strftime("%d/%m/%Y")

    regras = base_dados["regras"]
    faixas = base_dados["faixas"]
    lojas = base_dados["lojas"]
    alias_to_loja = base_dados["alias_to_loja"]

    arquivos_gerados = []
    pendencias = []

    for arquivo in arquivos_enviados:
        nome_arq = arquivo.name
        loja_key = identificar_loja(nome_arq, alias_to_loja)
        if not loja_key:
            pendencias.append({
                "arquivo": nome_arq,
                "loja": "NÃO IDENTIFICADA",
                "motivo": "Loja não encontrada na aba LOJAS da base consolidada",
            })
            continue

        info_loja = lojas[loja_key]
        usa_boleria = info_loja.get("sistema_codigo") == "BOLERIA"
        indice_ativo = base_dados["indice_boleria"] if usa_boleria else base_dados["indice_padrao"]
        origem_cod = "cod_boleria" if usa_boleria else "cod_linx/degust"

        df_ped = pd.read_excel(arquivo)
        df_ped.columns = [str(c).strip() for c in df_ped.columns]

        col_cod = next(
            (c for c in ["Código", "Codigo", "COD", "cod_boleria", "cod_linx", "cod_degust"] if c in df_ped.columns),
            None,
        )
        col_qtd = next(
            (c for c in ["Quantidade", "QTD", "Qtde", "quantidade"] if c in df_ped.columns),
            None,
        )
        col_desc = next(
            (c for c in ["Item", "Produto", "Descrição", "Descricao"] if c in df_ped.columns),
            None,
        )

        if not col_cod or not col_qtd:
            pendencias.append({
                "arquivo": nome_arq,
                "loja": loja_key,
                "motivo": "Colunas de Código ou Quantidade não encontradas na planilha",
            })
            continue

        grupos = {
            ("SECOS", "EUROBRASIL"): [],
            ("SECOS", "EUROFOODS"): [],
            ("GELADOS", "EUROBRASIL"): [],
            ("GELADOS", "EUROFOODS"): [],
        }

        for _, row in df_ped.iterrows():
            qtd = pd.to_numeric(row[col_qtd], errors="coerce")
            if pd.isna(qtd) or qtd <= 0:
                continue

            cod_norm = normalizar_chave(row[col_cod])
            if not cod_norm:
                continue

            desc_item = str(row.get(col_desc) or "").strip() if col_desc else ""
            candidatos = indice_ativo.get(cod_norm, [])

            if not candidatos:
                pendencias.append({
                    "arquivo": nome_arq,
                    "loja": loja_key,
                    "tabela_busca": origem_cod,
                    "codigo_enviado": row[col_cod],
                    "item_pedido": desc_item,
                    "quantidade": float(qtd),
                    "motivo": f"Código não encontrado na coluna '{origem_cod}' da base",
                })
                continue

            ranqueados = sorted(
                [(calcular_similaridade_nome(desc_item, c["descricao"]), c) for c in candidatos],
                key=lambda x: x[0],
                reverse=True,
            )
            melhor_score, prod = ranqueados[0]

            if col_desc and desc_item and melhor_score < limiar_similaridade:
                pendencias.append({
                    "arquivo": nome_arq,
                    "loja": loja_key,
                    "tabela_busca": origem_cod,
                    "codigo_enviado": row[col_cod],
                    "item_pedido": desc_item,
                    "produto_base_sugerido": f"{prod['cod_omie']} - {prod['descricao']}",
                    "similaridade_nome": f"{melhor_score:.0%}",
                    "quantidade": float(qtd),
                    "motivo": "Divergência entre código e descrição (item bloqueado)",
                })
                continue

            preco_ped = pd.to_numeric(row.get("Custo"), errors="coerce") if "Custo" in df_ped.columns else None
            preco_final = (
                float(preco_ped)
                if preco_ped is not None and pd.notna(preco_ped) and float(preco_ped) > 0
                else float(prod["preco_venda"])
            )

            chave_grupo = (prod["tipo"], prod["empresa"])
            if chave_grupo not in grupos:
                chave_grupo = (prod["tipo"], "EUROBRASIL")

            grupos[chave_grupo].append({
                "codigo_omie": prod["cod_omie"],
                "descricao": prod["descricao"],
                "quantidade": float(qtd),
                "preco": preco_final,
                "local_estoque": prod["local_estoque"],
            })

        for (tipo_carga, emp_destino), itens in grupos.items():
            if not itens:
                continue

            nome_arq_loja = loja_key.replace(" ", "_").replace(".", "")
            nome_saida = f"Omie_Pedido_{nome_arq_loja}_{tipo_carga}_{emp_destino}.xlsx"
            total_rs = sum(i["quantidade"] * i["preco"] for i in itens)
            parcela_gerada = resolver_parcela(total_rs, info_loja, tipo_carga, faixas)
            rota = info_loja.get("rota_secos") if tipo_carga == "SECOS" else info_loja.get("rota_gelados")

            conteudo_xlsx = gerar_bytes_omie(
                caminho_template=caminho_template,
                info_loja=info_loja,
                tipo_carga=tipo_carga,
                empresa_destino=emp_destino,
                regras=regras,
                faixas=faixas,
                itens=itens,
                data_faturamento=data_faturamento,
            )

            arquivos_gerados.append({
                "arquivo": nome_saida,
                "loja": loja_key,
                "cnpj": info_loja["cnpj"],
                "rota": rota or "SEM ROTA",
                "carga": tipo_carga,
                "empresa": emp_destino,
                "parcela": parcela_gerada,
                "itens": len(itens),
                "total": round(total_rs, 2),
                "bytes": conteudo_xlsx,
            })

    return arquivos_gerados, pendencias

def montar_pacote_zip(arquivos_filtrados: list[dict], pendencias: list[dict]) -> bytes:
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in arquivos_filtrados:
            zf.writestr(item["arquivo"], item["bytes"])

        if pendencias:
            df_pend = pd.DataFrame(pendencias)
            excel_pend = io.BytesIO()
            df_pend.to_excel(excel_pend, index=False)
            zf.writestr("pendencias_geracao.xlsx", excel_pend.getvalue())

    zip_buffer.seek(0)
    return zip_buffer.getvalue()

def gerar_omie_de_fotos(
    df_itens_confirmados: pd.DataFrame,
    base_dados: dict,
    caminho_template: Path,
    data_faturamento: str | None = None,
    limiar_similaridade: float = LIMIAR_SIMILARIDADE_NOME,
) -> tuple[list[dict], list[dict]]:
    if not data_faturamento:
        data_faturamento = datetime.now().strftime("%d/%m/%Y")

    regras = base_dados["regras"]
    faixas = base_dados["faixas"]
    lojas = base_dados["lojas"]
    alias_to_loja = base_dados["alias_to_loja"]

    arquivos_gerados = []
    pendencias = []

    if df_itens_confirmados.empty:
        return arquivos_gerados, pendencias

    for loja_raw, grp in df_itens_confirmados.groupby("loja"):
        loja_key = identificar_loja(str(loja_raw), alias_to_loja)
        if not loja_key:
            pendencias.append({
                "origem": "FOTO",
                "loja": str(loja_raw),
                "motivo": "Loja lida na foto não encontrada na aba LOJAS da base",
            })
            continue

        info_loja = lojas[loja_key]
        usa_boleria = info_loja.get("sistema_codigo") == "BOLERIA"
        indice_ativo = base_dados["indice_boleria"] if usa_boleria else base_dados["indice_padrao"]
        origem_cod = "cod_boleria" if usa_boleria else "cod_euro_base/linx/degust"

        itens_omie = []
        for _, row in grp.iterrows():
            status = normalizar_texto(row.get("status"))
            if status != "SEPARADO":
                if status == "FALTA":
                    pendencias.append({
                        "origem": "FOTO (FALTA)",
                        "loja": loja_key,
                        "cod_euro": row.get("cod_euro"),
                        "produto": row.get("produto"),
                        "quantidade": row.get("quantidade"),
                        "motivo": "Marcado como F (falta) na separação — removido do Omie",
                    })
                else:
                    pendencias.append({
                        "origem": "FOTO (DUVIDOSO)",
                        "loja": loja_key,
                        "cod_euro": row.get("cod_euro"),
                        "produto": row.get("produto"),
                        "quantidade": row.get("quantidade"),
                        "motivo": "Marcação duvidosa — revisar antes de importar",
                    })
                continue

            qtd = pd.to_numeric(row.get("quantidade"), errors="coerce")
            if pd.isna(qtd) or qtd <= 0:
                continue

            cod_norm = normalizar_chave(row.get("cod_euro"))
            desc_item = str(row.get("produto") or "").strip()
            candidatos = indice_ativo.get(cod_norm, []) if cod_norm else []

            if not candidatos:
                pendencias.append({
                    "origem": "FOTO",
                    "loja": loja_key,
                    "cod_euro": row.get("cod_euro"),
                    "produto": desc_item,
                    "quantidade": float(qtd),
                    "motivo": f"Código não encontrado na coluna '{origem_cod}' da base",
                })
                continue

            ranqueados = sorted(
                [(calcular_similaridade_nome(desc_item, c["descricao"]), c) for c in candidatos],
                key=lambda x: x[0],
                reverse=True,
            )
            melhor_score, prod = ranqueados[0]

            if desc_item and melhor_score < limiar_similaridade:
                pendencias.append({
                    "origem": "FOTO",
                    "loja": loja_key,
                    "cod_euro": row.get("cod_euro"),
                    "produto": desc_item,
                    "produto_base_sugerido": f"{prod['cod_omie']} - {prod['descricao']}",
                    "similaridade_nome": f"{melhor_score:.0%}",
                    "quantidade": float(qtd),
                    "motivo": "Divergência entre código e descrição (item bloqueado)",
                })
                continue

            itens_omie.append({
                "codigo_omie": prod["cod_omie"],
                "descricao": prod["descricao"],
                "quantidade": float(qtd),
                "preco": float(prod["preco_venda"]),
                "local_estoque": prod["local_estoque"],
            })

        if not itens_omie:
            continue

        tipo_carga = "SECOS"
        emp_destino = "EUROBRASIL"
        nome_arq_loja = loja_key.replace(" ", "_").replace(".", "")
        nome_saida = f"Omie_Pedido_{nome_arq_loja}_{tipo_carga}_{emp_destino}.xlsx"
        total_rs = sum(i["quantidade"] * i["preco"] for i in itens_omie)
        parcela_gerada = resolver_parcela(total_rs, info_loja, tipo_carga, faixas)
        rota = info_loja.get("rota_secos") or "SEM ROTA"

        conteudo_xlsx = gerar_bytes_omie(
            caminho_template=caminho_template,
            info_loja=info_loja,
            tipo_carga=tipo_carga,
            empresa_destino=emp_destino,
            regras=regras,
            faixas=faixas,
            itens=itens_omie,
            data_faturamento=data_faturamento,
        )

        arquivos_gerados.append({
            "arquivo": nome_saida,
            "loja": loja_key,
            "cnpj": info_loja["cnpj"],
            "rota": rota,
            "carga": tipo_carga,
            "empresa": emp_destino,
            "parcela": parcela_gerada,
            "itens": len(itens_omie),
            "total": round(total_rs, 2),
            "bytes": conteudo_xlsx,
        })

    return arquivos_gerados, pendencias