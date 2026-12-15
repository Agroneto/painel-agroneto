"""Gera visitas/dados.json (criptografado, uma senha por vendedor).

Cada vendedor só consegue abrir a própria parte, com a própria senha.
Senhas em VISITAS_SENHAS, no formato  joelson=...;clecia=...;orlando=...;adm=...
(adm abre todos os vendedores)

Fontes de dados (uma delas):
    python3 build_visitas.py --csv visitas_bi.csv carteira_bi.csv   (exportados do Power BI pelo Power Automate)
    python3 build_visitas.py --banco                      (rede da empresa, pyodbc)
    python3 build_visitas.py --pbix VISITAS.pbix CARTEIRA.pbix   (amostra a partir do cache do BI)
    python3 build_visitas.py --supervisor vis.json nomes.json VISITAS.pbix CARTEIRA.pbix
        (visitas recentes do SB Supervisor + carteira e histórico do BI)
"""
import base64, json, os, sys, datetime as dt
from collections import defaultdict

SERVIDOR = "10.1.3.241"
BANCO = "BI_AGRONETO"
# Carteira (como está no BI) -> nome curto, região
VENDEDORES = {
    "JOELSON - SERTAO/ALTO": ("joelson", "Joelson", "Sertão / Alto"),
    "CLECIA - AGRESTE": ("clecia", "Clécia", "Agreste"),
    "ORLANDO - MATA NORTE": ("orlando", "Orlando", "Mata Norte"),
}
COMPRAS = {}
SAIDA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "visitas", "dados.json")
ITER = 250_000


def ler_banco():
    import pyodbc
    drivers = [d for d in pyodbc.drivers() if "SQL Server" in d]
    con = pyodbc.connect(f"DRIVER={{{drivers[-1]}}};SERVER={SERVIDOR};DATABASE={BANCO};Trusted_Connection=yes;")
    cur = con.cursor()
    nomes = ",".join("?" * len(VENDEDORES))
    cur.execute(f"SELECT NOME_VENDEDOR, CODIGO_CLIENTE, NOME_CLIENTE, CIDADE_COBRANCA, UF_COBRANCA "
                f"FROM VW_BI_CADASTRO_CLIENTES WHERE ATIVO='S' AND NOME_VENDEDOR IN ({nomes})", *VENDEDORES)
    carteira = [tuple(r) for r in cur.fetchall()]
    cur.execute(f"SELECT NOME_VENDEDOR, CODIGO_CLIENTE, data_hora_inicial "
                f"FROM VW_BI_GESTAO_VISITAS_COMPLETO WHERE NOME_VENDEDOR IN ({nomes}) AND data_hora_inicial IS NOT NULL", *VENDEDORES)
    visitas = [(r[0], r[1], r[2]) for r in cur.fetchall()]
    return carteira, visitas, dt.date.today()


def ler_pbix(arq_visitas, arq_carteira):
    from pbixray import PBIXRay
    c = PBIXRay(arq_carteira).get_table("CADCLIENTES")
    c = c[(c.ATIVO == "S") & c.NOME_VENDEDOR.isin(list(VENDEDORES))]
    carteira = list(c[["NOME_VENDEDOR", "CODIGO_CLIENTE", "NOME_CLIENTE", "CIDADE_COBRANCA", "UF_COBRANCA"]].itertuples(index=False, name=None))
    m = PBIXRay(arq_visitas)
    v = m.get_table("VISITAS")
    v = v[v.NOME_VENDEDOR.isin(list(VENDEDORES)) & v.data_hora_inicial.notna()]
    # o cache do BI guarda só a data; recupera a hora da última visita quando existe
    g = m.get_table("GESTAO_VISITAS").dropna(subset=["data_hora_inicial"])
    horas = {(r.NOME_VENDEDOR, int(r.CODIGO_CLIENTE), r.data_hora_inicial.date()): r.data_hora_inicial.to_pydatetime() for r in g.itertuples()}
    visitas = []
    for r in v.itertuples():
        d = r.data_hora_inicial.date()
        visitas.append((r.NOME_VENDEDOR, int(r.CODIGO_CLIENTE), horas.get((r.NOME_VENDEDOR, int(r.CODIGO_CLIENTE), d), dt.datetime.combine(d, dt.time()))))
    ref = max(x[2] for x in visitas).date()
    return carteira, visitas, ref


def _csv(caminho):
    import csv, re
    with open(caminho, newline="", encoding="utf-8-sig") as f:
        linhas = list(csv.reader(f))
    cab = [re.sub(r".*\[(.*)\]$", r"\1", c).strip().upper() for c in linhas[0]]
    return [dict(zip(cab, l)) for l in linhas[1:] if any(x.strip() for x in l)]


def _data(v):
    v = v.strip()
    for f in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%m/%d/%Y %I:%M:%S %p", "%d/%m/%Y %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return dt.datetime.strptime(v.split(".")[0].replace("Z", ""), f)
        except ValueError:
            pass
    raise ValueError(f"data não reconhecida: {v!r}")


def ler_compras(arq):
    """compras_bi.csv: uma linha por nota (CODIGO_CLIENTE, DATA_NFE, TOTAL). Fica o dia de compra mais recente de cada cliente."""
    ult = {}
    for r in _csv(arq):
        data = (r.get("DATA_NFE") or r.get("DATA") or "").strip()
        if not r.get("CODIGO_CLIENTE") or not data:
            continue
        cod, d, v = int(float(r["CODIGO_CLIENTE"])), _data(data).date(), float(r.get("TOTAL") or 0)
        if cod not in ult or d > ult[cod][0]:
            ult[cod] = [d, v]
        elif d == ult[cod][0]:
            ult[cod][1] += v
    return {k: {"data": d.isoformat(), "valor": round(v, 2)} for k, (d, v) in ult.items()}


def ler_csv(arq_visitas, arq_carteira):
    """CSVs exportados do Power BI online pelo Power Automate (visitas_bi.csv e carteira_bi.csv)."""
    carteira = [(r["NOME_VENDEDOR"], int(float(r["CODIGO_CLIENTE"])), r.get("NOME_CLIENTE", ""), r.get("CIDADE", ""), r.get("UF", ""))
                for r in _csv(arq_carteira) if r.get("NOME_VENDEDOR") in VENDEDORES and r.get("CODIGO_CLIENTE")]
    visitas = [(r["NOME_VENDEDOR"], int(float(r["CODIGO_CLIENTE"])), _data(r["DATA"]))
               for r in _csv(arq_visitas) if r.get("NOME_VENDEDOR") in VENDEDORES and r.get("DATA", "").strip()]
    if not carteira:
        raise SystemExit("carteira_bi.csv sem clientes dos vendedores do painel.")
    # nome e cidade de clientes visitados fora da carteira (se a consulta trouxer essas colunas)
    extra = {}
    for r in _csv(arq_visitas):
        if r.get("CIDADE") and r.get("CODIGO_CLIENTE"):
            cod = int(float(r["CODIGO_CLIENTE"]))
            extra[cod] = {"cod": cod, "nome": (r.get("NOME_CLIENTE") or f"Cliente {cod}").strip(),
                          "cidade": r["CIDADE"].strip().title(), "uf": (r.get("UF") or "").strip()}
    hoje = dt.datetime.now(dt.timezone(dt.timedelta(hours=-3))).date()
    return carteira, visitas, hoje, extra


SUP = {"JOELSON": "JOELSON - SERTAO/ALTO", "CLECIA": "CLECIA - AGRESTE", "ORLANDO": "ORLANDO - MATA NORTE"}


def ler_supervisor(arq_vis, arq_nomes, arq_visitas_pbix, arq_carteira_pbix):
    """Carteira e histórico do cache do BI + visitas recentes exportadas do SB Supervisor."""
    carteira, hist, _ = ler_pbix(arq_visitas_pbix, arq_carteira_pbix)
    sup = json.load(open(arq_vis, encoding="utf-8"))
    nomes = json.load(open(arq_nomes, encoding="utf-8"))
    novas = []
    for nome, lst in sup.items():
        vend = SUP.get(nome.upper())
        if not vend:
            continue
        for cod, quando in lst:
            novas.append((vend, int(cod), dt.datetime.strptime(quando, "%d/%m/%Y %H:%M:%S")))
    inicio = min(v[2] for v in novas).date()
    visitas = [v for v in hist if v[2].date() < inicio] + novas
    extra = {}
    for cod, (n, end) in nomes.items():
        cid, _, uf = end.rpartition(" - ")
        extra[int(cod)] = {"cod": int(cod), "nome": n.strip(), "cidade": cid.strip().title(), "uf": uf.strip()}
    return carteira, visitas, dt.date.today(), extra


def montar(carteira, visitas, hoje, extra=None):
    extra = extra or {}
    inicio_mes = hoje.replace(day=1)
    cli = {}
    for vend, cod, nome, cid, uf in carteira:
        cli[(vend, int(cod))] = {"cod": int(cod), "nome": (nome or "").strip(), "cidade": (cid or "").strip().title(), "uf": (uf or "").strip()}
    ultima = {}
    por_dia = defaultdict(list)
    for vend, cod, quando in visitas:
        if isinstance(quando, dt.date) and not isinstance(quando, dt.datetime):
            quando = dt.datetime.combine(quando, dt.time())
        k = (vend, int(cod))
        if quando.date() <= hoje and (k not in ultima or quando > ultima[k]):
            ultima[k] = quando
        por_dia[(vend, quando.date())].append((int(cod), quando))
    saida = {"atualizado": dt.datetime.now().isoformat(timespec="minutes"), "hoje": hoje.isoformat(),
             "mes": inicio_mes.isoformat(), "vendedores": []}
    for vend, (vid, curto, regiao) in VENDEDORES.items():
        meus = {cod: c for (v, cod), c in cli.items() if v == vend}
        dias = sorted({d for (v, d) in por_dia if v == vend and inicio_mes <= d <= hoje})
        visitados = {cod for (v, d) in por_dia if v == vend and inicio_mes <= d <= hoje for cod, _ in por_dia[(v, d)]}

        def lista_dia(d):
            vistos, out = set(), []
            for cod, q in sorted(por_dia.get((vend, d), []), key=lambda x: x[1]):
                if cod in vistos: continue
                vistos.add(cod)
                c = meus.get(cod) or extra.get(cod) or {"cod": cod, "nome": f"Cliente {cod}", "cidade": "", "uf": ""}
                out.append({**c, "hora": q.strftime("%H:%M") if (q.hour or q.minute) else ""})
            return out
        faltando = []
        for cod, c in meus.items():
            if cod in visitados: continue
            u = ultima.get((vend, cod))
            faltando.append({**c, "ultima": u.date().isoformat() if u else None, "dias": (hoje - u.date()).days if u else None,
                             "compra": COMPRAS.get(cod)})
        # cidades: visitas do mês (cliente/dia), clientes visitados e cobertura da carteira
        cid = defaultdict(lambda: {"visitas": 0, "clientes": set(), "carteira": 0, "visitados_cart": 0})
        for c in meus.values():
            k = (c["cidade"] or "Sem cidade", c["uf"])
            cid[k]["carteira"] += 1
            if c["cod"] in visitados:
                cid[k]["visitados_cart"] += 1
        for (v, d), lst in por_dia.items():
            if v != vend or not (inicio_mes <= d <= hoje):
                continue
            for cod in {c for c, _ in lst}:
                c = meus.get(cod) or extra.get(cod)
                k = ((c["cidade"] or "Sem cidade"), c["uf"]) if c else ("Cidade não informada", "")
                cid[k]["visitas"] += 1
                cid[k]["clientes"].add(cod)
        cidades = [{"cidade": k[0], "uf": k[1], "visitas": x["visitas"], "clientes": len(x["clientes"]),
                    "carteira": x["carteira"], "visitados_cart": x["visitados_cart"]} for k, x in cid.items()]
        cidades.sort(key=lambda x: (x["cidade"] == "Cidade não informada", -x["visitas"], -x["carteira"], x["cidade"]))
        faltando.sort(key=lambda x: (x["dias"] is None, -(x["dias"] or 0)))
        faltando.sort(key=lambda x: (x["cidade"]))
        saida["vendedores"].append({
            "id": vid, "nome": curto, "regiao": regiao, "carteira": len(meus),
            "visitados_mes": len(visitados),  # como no BI: clientes distintos visitados no mês, da carteira ou não
            "visitados_carteira": len(visitados & set(meus)),
            "dias": {d.isoformat(): lista_dia(d) for d in dias[-7:]},
            "faltando": faltando,
            "cidades": cidades,
        })
    return saida


def criptografar(dados, senha):
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
    salt, iv = os.urandom(16), os.urandom(12)
    chave = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=ITER).derive(senha.encode())
    ct = AESGCM(chave).encrypt(iv, json.dumps(dados, ensure_ascii=False, separators=(",", ":")).encode(), None)
    b = lambda x: base64.b64encode(x).decode()
    return {"v": 1, "iter": ITER, "salt": b(salt), "iv": b(iv), "ct": b(ct)}


def senhas():
    bruto = os.environ.get("VISITAS_SENHAS", "")
    s = dict(p.split("=", 1) for p in bruto.split(";") if "=" in p)
    ids = {v[0] for v in VENDEDORES.values()}
    falta = ids - set(s)
    if falta:
        raise SystemExit("Faltam senhas em VISITAS_SENHAS para: " + ", ".join(sorted(falta)))
    if "adm" not in s:
        raise SystemExit("Falta a senha do administrador (adm=...) em VISITAS_SENHAS.")
    if len(set(s[i] for i in ids | {"adm"})) < len(ids) + 1:
        raise SystemExit("Cada vendedor precisa de uma senha diferente.")
    return s


if __name__ == "__main__":
    S = senhas()
    if len(sys.argv) > 1 and sys.argv[1] == "--pbix":
        carteira, visitas, hoje = ler_pbix(sys.argv[2], sys.argv[3])
    elif len(sys.argv) > 1 and sys.argv[1] == "--banco":
        carteira, visitas, hoje = ler_banco()
    elif len(sys.argv) > 1 and sys.argv[1] == "--csv":
        carteira, visitas, hoje, extra = ler_csv(sys.argv[2], sys.argv[3])
        if len(sys.argv) > 4 and os.path.exists(sys.argv[4]):
            COMPRAS.update(ler_compras(sys.argv[4]))
    elif len(sys.argv) > 1 and sys.argv[1] == "--supervisor":
        carteira, visitas, hoje, extra = ler_supervisor(*sys.argv[2:6])
    else:
        raise SystemExit(__doc__)
    dados = montar(carteira, visitas, hoje, locals().get("extra"))
    comum = {k: dados[k] for k in ("atualizado", "hoje", "mes")}
    comum["amostra"] = sys.argv[1] == "--pbix"
    comum["compras"] = bool(COMPRAS)
    packs = [criptografar({**comum, "vendedor": v}, S[v["id"]]) for v in dados["vendedores"]]
    packs.append(criptografar({**comum, "vendedores": dados["vendedores"]}, S["adm"]))
    import random; random.shuffle(packs)  # a ordem não revela quem é quem
    with open(SAIDA, "w", encoding="utf-8") as f:
        json.dump({"v": 2, "gerado_em": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"), "packs": packs}, f)
    for v in dados["vendedores"]:
        print(f'{v["nome"]}: {v["visitados_mes"]}/{v["carteira"]} visitados no mês, {len(v["faltando"])} faltando, dias: {list(v["dias"])}')
