"""Baixa da API pública TED do Transferegov os planos de ação de uma unidade
gestora (padrão: IFAP, UG 158150) e gera o arquivo usado no painel "TEDs do IFAP".

Uso:
    python atualizar_ted_ifap.py                 # IFAP, grava ted-ifap-planos.json
    python atualizar_ted_ifap.py --ug 158150 --saida outro.json

Gera também ted-ifap-funcern.json (contratos com a FUNCERN) e
ted-ifap-outras-fundacoes.json (contratos com outras fundações de apoio).
Só usa a biblioteca padrão do Python (3.8+).
"""
import argparse
import json
import re
import sys
import time
import urllib.parse
import urllib.request
from collections import defaultdict
from pathlib import Path

BASE = "https://api-publica.transferegov.gestao.gov.br/ted"


def baixar(caminho, **filtros):
    """Lê todas as páginas de um endpoint, com até 3 tentativas por página."""
    linhas, pagina = [], 1
    while True:
        qs = urllib.parse.urlencode({**filtros, "pagina": pagina, "tamanho_da_pagina": 100})
        url = f"{BASE}/{caminho}?{qs}"
        for tentativa in range(3):
            try:
                with urllib.request.urlopen(url, timeout=60) as r:
                    dados = json.load(r)
                break
            except Exception as erro:
                if tentativa == 2:
                    raise RuntimeError(f"Falha ao ler {url}: {erro}") from erro
                time.sleep(2 * (tentativa + 1))
        linhas += dados["data"]
        if pagina >= dados["total_pages"]:
            return linhas
        pagina += 1


def coletar(ug):
    planos = baixar("planos-acao", unidade_descentralizada_gestora=ug)
    termos, repassado, metas, programas = {}, defaultdict(float), defaultdict(int), {}

    for i, p in enumerate(planos, 1):
        pid = p["id_plano_acao"]
        print(f"  plano {i}/{len(planos)}: {p['codigo_plano_acao']}", file=sys.stderr)
        for t in baixar("termos-execucao", id_plano_acao=pid):
            termos[pid] = t
        for n in baixar("notas-credito", id_plano_acao=pid):
            for e in baixar("eventos", id_nota=n["id_nota"]):
                repassado[pid] += e["vl_evento"] or 0
        metas[pid] = len(baixar("planos-acao-metas", id_plano_acao=pid))
        if p["id_programa"] not in programas:
            pr = baixar("programas", id_programa=p["id_programa"])
            programas[p["id_programa"]] = pr[0] if pr else {}

    linhas = []
    for p in sorted(planos, key=lambda p: p["dt_inicio_vigencia"] or ""):
        pid, pr, t = p["id_plano_acao"], programas[p["id_programa"]], termos.get(p["id_plano_acao"], {})
        linhas.append({
            "codigo": p["codigo_plano_acao"],
            "ano": p["aa_ano_plano_acao"],
            "situacao_plano": p["tx_situacao_plano_acao"],
            "situacao_termo": t.get("tx_situacao_termo") or "SEM_TERMO",
            "concedente": pr.get("sigla_unidade_descentralizadora"),
            "orgao_superior": pr.get("sigla_descentralizadora_sup"),
            "concedente_nome": pr.get("unidade_descentralizadora"),
            "orgao_superior_nome": pr.get("descentralizadora_sup"),
            "programa": (pr.get("tx_nome_programa") or "").strip(),
            "objeto": (p["tx_objeto_plano_acao"] or "").strip(),
            "valor_total": p["vl_total_plano_acao"],
            "valor_repassado_nc": round(repassado[pid], 2),
            "inicio_vigencia": p["dt_inicio_vigencia"],
            "fim_vigencia": p["dt_fim_vigencia"],
            "assinatura_termo": t.get("dt_assinatura_termo"),
            "processo_sei": t.get("tx_num_processo_sei"),
            "metas": metas[pid],
        })
    return linhas


CONTRATOS = "https://contratos.comprasnet.gov.br/api/contrato"
FUNCERN_CNPJ = "02.852.277/0001-78"
ORGAO_IFAP = "26426"  # todas as unidades gestoras do IFAP (Reitoria e campi)
_cache_contratos = {}


def contratos_do_ifap(ug):
    """Contratos de todas as unidades gestoras do IFAP (órgão 26426), lidos uma vez por execução.
    Para outra UG que não a do IFAP, lê só os contratos daquela UG."""
    url = f"{CONTRATOS}/orgao/{ORGAO_IFAP}" if ug == "158150" else f"{CONTRATOS}/ug/{ug}"
    if url not in _cache_contratos:
        _cache_contratos[url] = ler_url(url)
    return _cache_contratos[url]


def ug_do_contrato(c):
    return c["contratante"]["orgao"]["unidade_gestora"]["codigo"]


def ler_url(url):
    for tentativa in range(3):
        try:
            with urllib.request.urlopen(url, timeout=120) as r:
                return json.load(r)
        except Exception as erro:
            if tentativa == 2:
                raise RuntimeError(f"Falha ao ler {url}: {erro}") from erro
            time.sleep(2 * (tentativa + 1))


def valor_br(s):
    return float((s or "0").replace(".", "").replace(",", "."))


def projeto(objeto):
    """Extrai o nome do projeto do texto padrão dos contratos com fundação."""
    t = " ".join((objeto or "").split())
    m = re.search(r"EXECUÇÃO D(?:E|O|AS)\s+(?!EMPREITADA)(.+)$", t)
    if not m:
        return t
    t = m.group(1)
    prefixos = r"^(?:PROJETO\b|AÇÕES PREVISTAS NO PLANO DE TRABALHO DO\b|DAS AÇÕES PREVISTAS NO PLANO DE TRABALHO DO\b|NOS TERMOS DA PROPOSTA DE TRABALHO DO\b|[\s:\-–])+"
    t = re.sub(prefixos, "", t)
    t = re.split(r" - O PRESENTE PROJETO|, NOS TERMOS D|, DE NATUREZA| NOS TERMOS DO TED", t)[0]
    return t.strip(" “”\"'-–:")


def palavras(s):
    return {w for w in re.findall(r"\w+", (s or "").upper()) if len(w) > 4}


def coletar_funcern(ug, planos):
    """Contratos do IFAP (todas as UGs) com a FUNCERN (Contratos.gov.br) e o plano TED de mesmo valor."""
    linhas = []
    for c in contratos_do_ifap(ug):
        if c["fornecedor"]["cnpj_cpf_idgener"] != FUNCERN_CNPJ:
            continue
        valor = valor_br(c["valor_global"])
        ted = [p for p in planos
               if abs(p["valor_total"] - valor) < 0.01 or abs(p["valor_repassado_nc"] - valor) < 0.01]
        if len(ted) > 1:  # mesmo valor em mais de um plano: fica o de objeto mais parecido, se houver um só
            nota = {p["codigo"]: len(palavras(p["objeto"]) & palavras(c["objeto"])) for p in ted}
            melhor = max(nota.values())
            if list(nota.values()).count(melhor) == 1:
                ted = [p for p in ted if nota[p["codigo"]] == melhor]
        ted = [p["codigo"] for p in ted]
        pago = pago_rp = 0.0
        for e in ler_url(c["links"]["empenhos"]):
            pago += valor_br(e["pago"])
            pago_rp += valor_br(e["rppago"])
        linhas.append({
            "numero": c["numero"],
            "processo": c["processo"],
            "projeto": projeto(c["objeto"]),
            "objeto": " ".join((c["objeto"] or "").split()),
            "modalidade": c["modalidade"],
            "situacao": c["situacao"],
            "data_assinatura": c["data_assinatura"],
            "vigencia_inicio": c["vigencia_inicio"],
            "vigencia_fim": c["vigencia_fim"],
            "valor_global": valor,
            "pago_aprox": round(pago + pago_rp, 2),
            "plano_ted": " / ".join(ted),
        })
    return sorted(linhas, key=lambda l: l["vigencia_inicio"] or "")


# Siglas conhecidas das fundações de apoio (as demais aparecem pelo nome completo).
SIGLAS_FUNDACOES = {
    FUNCERN_CNPJ: "FUNCERN",
    "04.623.300/0001-88": "FAEPI",
}


def eh_fundacao_de_apoio(contrato):
    """Fundação de apoio (Lei 8.958/1994): fundação contratada para gerenciar recursos de projetos.
    Exclui fundações contratadas para outros serviços, como organização de concurso público."""
    nome = (contrato["fornecedor"]["nome"] or "").upper()
    objeto = (contrato["objeto"] or "").upper()
    return "FUNDACAO" in nome and ("APOIO" in nome or "GERENCIAMENTO DE RECURSOS" in objeto)


def coletar_outras_fundacoes(ug, planos):
    """Contratos do IFAP (todas as UGs) com fundações de apoio além da FUNCERN, encontradas automaticamente."""
    linhas = []
    for c in contratos_do_ifap(ug):
        cnpj = c["fornecedor"]["cnpj_cpf_idgener"]
        if cnpj == FUNCERN_CNPJ or not eh_fundacao_de_apoio(c):
            continue
        valor = valor_br(c["valor_global"])
        ted = [p for p in planos
               if abs(p["valor_total"] - valor) < 0.01 or abs(p["valor_repassado_nc"] - valor) < 0.01]
        if len(ted) > 1:
            # proporção das palavras do objeto do plano que aparecem no contrato (não favorece objetos longos)
            nota = {p["codigo"]: len(palavras(p["objeto"]) & palavras(c["objeto"])) / max(len(palavras(p["objeto"])), 1)
                    for p in ted}
            melhor = max(nota.values())
            if list(nota.values()).count(melhor) == 1:
                ted = [p for p in ted if nota[p["codigo"]] == melhor]
        pago = 0.0
        for e in ler_url(c["links"]["empenhos"]):
            pago += valor_br(e["pago"]) + valor_br(e["rppago"])
        linhas.append({
            "ug": ug_do_contrato(c),
            "fundacao_cnpj": cnpj,
            "fundacao_nome": c["fornecedor"]["nome"],
            "fundacao_sigla": SIGLAS_FUNDACOES.get(cnpj, ""),
            "numero": c["numero"],
            "processo": c["processo"],
            "projeto": re.sub(r"^DE\s+", "", projeto(c["objeto"])),
            "objeto": " ".join((c["objeto"] or "").split()),
            "modalidade": c["modalidade"],
            "situacao": c["situacao"],
            "data_assinatura": c["data_assinatura"],
            "vigencia_inicio": c["vigencia_inicio"],
            "vigencia_fim": c["vigencia_fim"],
            "valor_global": valor,
            "pago_aprox": round(pago, 2),
            "plano_ted": " / ".join(p["codigo"] for p in ted),
        })
    return sorted(linhas, key=lambda l: (l["fundacao_nome"], l["vigencia_inicio"] or ""))


def fundacoes_nao_classificadas(ug):
    """Contratos do IFAP com fornecedores que parecem fundações, mas que a regra NÃO tratou como fundação
    de apoio (ex.: fundação contratada para concurso). Servem para conferência humana a cada atualização."""
    saida = []
    for c in contratos_do_ifap(ug):
        nome = (c["fornecedor"]["nome"] or "").upper()
        if ("FUNDACAO" in nome or "FUNDAÇÃO" in nome) and not eh_fundacao_de_apoio(c):
            saida.append({
                "ug": ug_do_contrato(c),
                "fornecedor_cnpj": c["fornecedor"]["cnpj_cpf_idgener"],
                "fornecedor_nome": c["fornecedor"]["nome"],
                "numero": c["numero"],
                "valor_global": valor_br(c["valor_global"]),
                "vigencia_inicio": c["vigencia_inicio"],
                "objeto": " ".join((c["objeto"] or "").split())[:300],
            })
    return saida


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--ug", default="158150", help="código da unidade gestora descentralizada (IFAP = 158150)")
    ap.add_argument("--saida", default="ted-ifap-planos.json", help="arquivo JSON de saída")
    ap.add_argument("--saida-funcern", default="ted-ifap-funcern.json", help="arquivo JSON dos contratos com a FUNCERN")
    ap.add_argument("--saida-outras", default="ted-ifap-outras-fundacoes.json",
                    help="arquivo JSON dos contratos com outras fundações de apoio")
    args = ap.parse_args()

    with urllib.request.urlopen(f"{BASE}/data-atualizacao", timeout=60) as r:
        carga = json.load(r)["data_ultima_atualizacao"]
    print(f"Última carga da API: {carga}", file=sys.stderr)

    linhas = coletar(args.ug)
    Path(args.saida).write_text(json.dumps(linhas, ensure_ascii=False, indent=0), encoding="utf-8")

    total = sum(l["valor_total"] for l in linhas)
    nc = sum(l["valor_repassado_nc"] for l in linhas)
    print(f"{len(linhas)} planos | pactuado R$ {total:,.2f} | notas de crédito R$ {nc:,.2f}")
    print(f"Gravado em {Path(args.saida).resolve()}")

    funcern = coletar_funcern(args.ug, linhas)
    Path(args.saida_funcern).write_text(json.dumps(funcern, ensure_ascii=False, indent=0), encoding="utf-8")
    print(f"{len(funcern)} contratos com a FUNCERN | valor global R$ {sum(l['valor_global'] for l in funcern):,.2f}"
          f" | pago (aprox.) R$ {sum(l['pago_aprox'] for l in funcern):,.2f}")
    print(f"Gravado em {Path(args.saida_funcern).resolve()}")

    outras = coletar_outras_fundacoes(args.ug, linhas)
    Path(args.saida_outras).write_text(json.dumps(outras, ensure_ascii=False, indent=0), encoding="utf-8")
    for nome in sorted({c["fundacao_nome"] for c in outras}):
        lista = [c for c in outras if c["fundacao_nome"] == nome]
        print(f"{len(lista)} contratos com {nome} | valor global R$ {sum(c['valor_global'] for c in lista):,.2f}"
              f" | pago (aprox.) R$ {sum(c['pago_aprox'] for c in lista):,.2f}")
    print(f"Gravado em {Path(args.saida_outras).resolve()}")

    revisar = fundacoes_nao_classificadas(args.ug)
    print(f"\nFundações com contrato no IFAP NÃO classificadas como fundação de apoio (conferir): {len(revisar)}")
    for r in revisar:
        print(f"  - UG {r['ug']} | {r['fornecedor_nome']} ({r['fornecedor_cnpj']}) | contrato {r['numero']} | "
              f"R$ {r['valor_global']:,.2f} | {r['objeto'][:150]}")


if __name__ == "__main__":
    main()
