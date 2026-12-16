"""Gera clientes/dados.json (criptografado) para o painel de recuperação de clientes.

    PAINEL_SENHA=... python3 build_clientes.py compras_bi.csv carteira_bi.csv visitas_bi.csv

Coligados: clientes/coligados.json (criptografado com a mesma senha) diz quais códigos somar no principal
("ligar": {coligado: principal}) e quais mostrar em linha própria ("separar"). Para gravar uma lista nova:

    PAINEL_SENHA=... python3 build_clientes.py --coligados lista.json

Compara os últimos 12 meses com os 12 anteriores, contando da última nota do arquivo.
"""
import base64, datetime as dt, json, os, statistics, sys
from collections import defaultdict
from build_visitas import VENDEDORES, _csv, _data, criptografar

PASTA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "clientes")
SAIDA = os.path.join(PASTA, "dados.json")
COLIGADOS = os.path.join(PASTA, "coligados.json")
AGIR = ("Parou", "Atrasado", "Em queda")
SIGLAS = {"LTDA", "LTDA.", "ME", "EPP", "EIRELI", "SA", "MEI"}
MINUSCULAS = {"DE", "DA", "DO", "DAS", "DOS", "E"}


def nome(s):
    out = []
    for i, w in enumerate((s or "").upper().split()):
        if w in SIGLAS or (len(w) == 1 and not (i > 1 and w in MINUSCULAS)):
            out.append(w)
        elif i and w in MINUSCULAS:
            out.append(w.lower())
        else:
            out.append(w[0] + w[1:].lower())
    return " ".join(out)


def menos_um_ano(d, anos=1):
    try:
        return d.replace(year=d.year - anos)
    except ValueError:  # 29/02
        return d.replace(year=d.year - anos, day=28)


def decifrar(pack, senha):
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
    b = base64.b64decode
    chave = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=b(pack["salt"]), iterations=pack["iter"]).derive(senha.encode())
    return json.loads(AESGCM(chave).decrypt(b(pack["iv"]), b(pack["ct"]), None))


def ler_coligados(senha):
    if not os.path.exists(COLIGADOS):
        return {}
    with open(COLIGADOS, encoding="utf-8") as f:
        return decifrar(json.load(f), senha)


def conferir_coligados(lista):
    ligar = {int(k): int(v["principal"]) for k, v in lista.get("ligar", {}).items()}
    for c, p in ligar.items():
        if p == c or p in ligar:
            raise SystemExit(f"Coligado {c}: o principal {p} também está como coligado.")
        if str(c) in lista.get("separar", {}):
            raise SystemExit(f"O código {c} está em ligar e em separar.")


def montar(arq_compras, arq_carteira, arq_visitas, coligados=None):
    coligados = coligados or {}
    ligar = {int(k): v for k, v in coligados.get("ligar", {}).items()}
    raiz = lambda c: int(ligar[c]["principal"]) if c in ligar else c
    notas = [(int(float(r["CODIGO_CLIENTE"])), _data(r["DATA_NFE"]).date(), float(r["TOTAL"] or 0))
             for r in _csv(arq_compras) if r.get("CODIGO_CLIENTE") and r.get("DATA_NFE")]
    compras = [(raiz(c), d, v) for c, d, v in notas]
    carteira = [r for r in _csv(arq_carteira) if r.get("CODIGO_CLIENTE")]
    na_carteira = {int(float(r["CODIGO_CLIENTE"])) for r in carteira}
    carteira += [{"CODIGO_CLIENTE": c, "NOME_VENDEDOR": x["vendedor"], "NOME_CLIENTE": x["nome"], "CIDADE": x["cidade"], "UF": x["uf"]}
                 for c, x in coligados.get("separar", {}).items() if int(c) not in na_carteira]
    if not compras:
        raise SystemExit("compras_bi.csv sem notas.")
    if not carteira:
        raise SystemExit("carteira_bi.csv sem clientes.")
    hoje = max(d for _, d, _ in compras)
    i1, i2 = menos_um_ano(hoje), menos_um_ano(hoje, 2)

    meses, (a, m) = [], (min(d for _, d, _ in compras).year, min(d for _, d, _ in compras).month)
    while (a, m) <= (hoje.year, hoje.month):
        meses.append(f"{a}-{m:02d}")
        a, m = (a + 1, 1) if m == 12 else (a, m + 1)
    pos = {k: i for i, k in enumerate(meses)}

    atual, anterior, datas, mensal = defaultdict(float), defaultdict(float), defaultdict(set), {}
    for cod, d, v in compras:
        if v > 0:
            datas[cod].add(d)
        if d > i1:
            atual[cod] += v
        elif d > i2:
            anterior[cod] += v
        mensal.setdefault(cod, [0.0] * len(meses))[pos[f"{d.year}-{d.month:02d}"]] += v
    visita = {}
    for r in _csv(arq_visitas):
        if r.get("CODIGO_CLIENTE") and (r.get("DATA") or "").strip():
            cod, d = raiz(int(float(r["CODIGO_CLIENTE"]))), _data(r["DATA"]).date()
            if d <= hoje and d > visita.get(cod, dt.date.min):
                visita[cod] = d

    propria = defaultdict(float)
    for c, d, v in notas:
        if d > i1:
            propria[c] += v
    grupo = defaultdict(list)
    for c, x in sorted(ligar.items()):
        grupo[int(x["principal"])].append({"cod": c, "nome": nome(x["nome"]), "atual": round(propria.get(c, 0), 2)})

    clientes, vistos = [], set()
    for r in carteira:
        cod = int(float(r["CODIGO_CLIENTE"]))
        if cod in vistos or cod in ligar:
            continue
        vistos.add(cod)
        ds = sorted(datas.get(cod, ()))
        gaps = [(y - x).days for x, y in zip(ds, ds[1:])]
        ritmo = statistics.median(gaps) if gaps else None
        dias = (hoje - ds[-1]).days if ds else None
        at, an = round(atual.get(cod, 0), 2), round(anterior.get(cod, 0), 2)
        if not ds:
            sit = "Sem compra"
        elif an > 0 and at <= 0:
            sit = "Parou"
        elif len(ds) >= 6 and dias >= 30 and dias > 2 * ritmo:
            sit = "Atrasado"
        elif an >= 5000 and at < 0.7 * an:
            sit = "Em queda"
        else:
            sit = "Sem alerta"
        v = visita.get(cod)
        clientes.append({
            "cod": cod, "nome": nome(r.get("NOME_CLIENTE")), "cidade": nome(r.get("CIDADE")), "uf": (r.get("UF") or "").strip(),
            "vend": VENDEDORES[r["NOME_VENDEDOR"]][1] if r["NOME_VENDEDOR"] in VENDEDORES else nome(r["NOME_VENDEDOR"]),
            "sit": sit, "cls": "C", "atual": at, "ant": an, "perda": round(max(an - at, 0), 2),
            "ult": ds[-1].isoformat() if ds else None, "dias": dias, "ritmo": ritmo,
            "vis": v.isoformat() if v else None, "dvis": (hoje - v).days if v else None,
            "col": grupo.get(cod, []), "proprio": round(propria.get(cod, 0), 2),
            "m": [round(x) for x in mensal[cod]] if cod in mensal else [],
        })
    total, acum = sum(c["atual"] + c["ant"] for c in clientes), 0
    for c in sorted(clientes, key=lambda c: -(c["atual"] + c["ant"])):
        p = acum / total if total else 1
        c["cls"] = "A" if p < 0.8 else "B" if p < 0.95 else "C"
        acum += c["atual"] + c["ant"]
    clientes.sort(key=lambda c: -c["perda"])
    fora = [(cod, v) for cod, d, v in compras if d > i1 and v > 0 and cod not in vistos]
    return {"hoje": hoje.isoformat(), "atualizado": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"), "meses": meses,
            "fora_clientes": len({c for c, _ in fora}), "fora_valor": round(sum(v for _, v in fora), 2), "clientes": clientes}


if __name__ == "__main__":
    senha = os.environ.get("PAINEL_SENHA")
    if senha and len(sys.argv) == 3 and sys.argv[1] == "--coligados":
        with open(sys.argv[2], encoding="utf-8") as f:
            lista = json.load(f)
        conferir_coligados(lista)
        with open(COLIGADOS, "w", encoding="utf-8") as f:
            json.dump(criptografar(lista, senha), f)
        print(f'{len(lista["ligar"])} coligados para somar, {len(lista["separar"])} em linha própria.')
        raise SystemExit(0)
    if not senha or len(sys.argv) != 4:
        raise SystemExit(__doc__)
    dados = montar(*sys.argv[1:4], ler_coligados(senha))
    with open(SAIDA, "w", encoding="utf-8") as f:
        json.dump(criptografar(dados, senha), f)
    agir = [c for c in dados["clientes"] if c["sit"] in AGIR]
    print("RESUMO " + json.dumps({"dados_ate": dados["hoje"], "carteira": len(dados["clientes"]), "agir": len(agir),
                                  "perda": round(sum(c["perda"] for c in agir), 2),
                                  **{s: sum(c["sit"] == s for c in agir) for s in AGIR}}, ensure_ascii=False))
