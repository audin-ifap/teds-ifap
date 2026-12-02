"""Atualiza os dados do painel público "TEDs do IFAP".

Baixa os planos de ação TED (Transferegov) e os contratos com a FUNCERN
(Contratos.gov.br), grava data/planos.json, data/funcern.json e data/meta.json
e gera downloads/ted-ifap.pdf e downloads/ted-ifap.xlsx.

Rode a partir da raiz do repositório:
    python scripts/atualizar_site.py

Regras de segurança:
- se a API TED falhar ou devolver muito menos planos do que a versão publicada,
  o script termina com erro e NADA é gravado (o painel continua com a versão anterior);
- se só a API de contratos falhar, os contratos anteriores são mantidos e o
  painel avisa que essa parte não foi atualizada.
"""
import json
import re
import sys
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import atualizar_ted_ifap as api  # noqa: E402
import gerar_publicacao as pub  # noqa: E402

UG = "158150"

# Siglas conhecidas das fundações de apoio (as demais aparecem pelo nome completo).
SIGLAS = {
    "02.852.277/0001-78": "FUNCERN",
    "04.623.300/0001-88": "FAEPI",
}


def eh_fundacao_de_apoio(contrato):
    """Fundação de apoio (Lei 8.958/1994): fundação contratada para gerenciar recursos de projetos.
    Exclui fundações contratadas para outros serviços, como organização de concurso público."""
    nome = (contrato["fornecedor"]["nome"] or "").upper()
    objeto = (contrato["objeto"] or "").upper()
    return "FUNDACAO" in nome and ("APOIO" in nome or "GERENCIAMENTO DE RECURSOS" in objeto)


def coletar_outras_fundacoes(ug, planos):
    """Contratos da UG com fundações de apoio que não a FUNCERN, no mesmo formato de coletar_funcern."""
    linhas = []
    for c in api.ler_url(f"{api.CONTRATOS}/ug/{ug}"):
        cnpj = c["fornecedor"]["cnpj_cpf_idgener"]
        if cnpj == api.FUNCERN_CNPJ or not eh_fundacao_de_apoio(c):
            continue
        valor = api.valor_br(c["valor_global"])
        ted = [p for p in planos
               if abs(p["valor_total"] - valor) < 0.01 or abs(p["valor_repassado_nc"] - valor) < 0.01]
        if len(ted) > 1:
            # proporção das palavras do objeto do plano que aparecem no contrato (não favorece objetos longos)
            nota = {p["codigo"]: len(api.palavras(p["objeto"]) & api.palavras(c["objeto"])) / max(len(api.palavras(p["objeto"])), 1)
                    for p in ted}
            melhor = max(nota.values())
            if list(nota.values()).count(melhor) == 1:
                ted = [p for p in ted if nota[p["codigo"]] == melhor]
        pago = 0.0
        for e in api.ler_url(c["links"]["empenhos"]):
            pago += api.valor_br(e["pago"]) + api.valor_br(e["rppago"])
        linhas.append({
            "fundacao_cnpj": cnpj,
            "fundacao_nome": c["fornecedor"]["nome"],
            "fundacao_sigla": SIGLAS.get(cnpj, ""),
            "numero": c["numero"],
            "processo": c["processo"],
            "projeto": re.sub(r"^DE\s+", "", api.projeto(c["objeto"])),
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
RAIZ = Path(__file__).resolve().parent.parent
DADOS = RAIZ / "data"
DOWNLOADS = RAIZ / "downloads"


def ler(caminho, padrao):
    return json.loads(caminho.read_text(encoding="utf-8")) if caminho.exists() else padrao


def gravar(caminho, conteudo):
    caminho.write_text(json.dumps(conteudo, ensure_ascii=False, indent=0), encoding="utf-8")


def main():
    DADOS.mkdir(exist_ok=True)
    DOWNLOADS.mkdir(exist_ok=True)
    planos_ant = ler(DADOS / "planos.json", [])
    funcern_ant = ler(DADOS / "funcern.json", [])
    meta_ant = ler(DADOS / "meta.json", {})

    with urllib.request.urlopen(f"{api.BASE}/data-atualizacao", timeout=60) as r:
        carga = json.load(r)["data_ultima_atualizacao"]
    print(f"Última carga da API TED: {carga}")

    planos = api.coletar(UG)
    if not planos:
        sys.exit("ERRO: a API TED não devolveu nenhum plano. Nada foi gravado.")
    if planos_ant and len(planos) < 0.7 * len(planos_ant):
        sys.exit(f"ERRO: a API TED devolveu {len(planos)} planos, contra {len(planos_ant)} na versão "
                 "publicada. Queda grande demais para publicar sem conferência. Nada foi gravado.")

    agora = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    try:
        funcern = api.coletar_funcern(UG, planos)
        if funcern_ant and not funcern:
            raise RuntimeError("a API de contratos não devolveu nenhum contrato com a FUNCERN")
        funcern_ok, funcern_em = True, agora
    except Exception as erro:  # API do Contratos.gov.br fora do ar: mantém a versão anterior
        print(f"AVISO: contratos com a FUNCERN não atualizados ({erro}). Mantida a versão anterior.")
        funcern, funcern_ok = funcern_ant, False
        funcern_em = meta_ant.get("funcern_atualizado_em")

    outras_ant = ler(DADOS / "outras-fundacoes.json", [])
    try:
        outras = coletar_outras_fundacoes(UG, planos)
        outras_ok, outras_em = True, agora
    except Exception as erro:
        print(f"AVISO: contratos com outras fundações não atualizados ({erro}). Mantida a versão anterior.")
        outras, outras_ok = outras_ant, False
        outras_em = meta_ant.get("outras_atualizado_em")

    gravar(DADOS / "planos.json", planos)
    gravar(DADOS / "funcern.json", funcern)
    gravar(DADOS / "outras-fundacoes.json", outras)
    gravar(DADOS / "meta.json", {
        "carga_api_ted": carga,
        "gerado_em": agora,
        "funcern_atualizado": funcern_ok,
        "funcern_atualizado_em": funcern_em,
        "outras_atualizado": outras_ok,
        "outras_atualizado_em": outras_em,
        "ug": UG,
    })

    data = carga[:10]
    pub.gerar_pdf(planos, data, str(DOWNLOADS / "ted-ifap.pdf"), funcern)
    pub.gerar_xlsx(planos, data, str(DOWNLOADS / "ted-ifap.xlsx"), funcern)

    print(f"{len(planos)} planos | pactuado R$ {sum(p['valor_total'] for p in planos):,.2f}")
    print(f"{len(funcern)} contratos com a FUNCERN | valor global R$ {sum(c['valor_global'] for c in funcern):,.2f}"
          f" | pago (aprox.) R$ {sum(c['pago_aprox'] for c in funcern):,.2f}")
    for nome in sorted({c["fundacao_nome"] for c in outras}):
        lista = [c for c in outras if c["fundacao_nome"] == nome]
        print(f"{len(lista)} contratos com {nome} | valor global R$ {sum(c['valor_global'] for c in lista):,.2f}")


if __name__ == "__main__":
    main()
