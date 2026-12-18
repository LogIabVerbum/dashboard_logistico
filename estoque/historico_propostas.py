"""
Histórico de alterações nas propostas do CRM (07/12/2026)

A cada atualização da Estimativa de Vendas:
  1. tira uma "foto" das propostas que o dash leu (valor, temperatura, status, tipo, vendedor,
     alunos, se entra na demanda e os itens com quantidade);
  2. compara com a foto da atualização anterior;
  3. se algo mudou, guarda a foto nova e acrescenta a comparação em alteracoes.json.

Os arquivos ficam em  estoque\\historico_propostas\\ :
  foto_AAAA-MM-DD_HHMM.json   -> foto de cada atualização em que houve mudança (guarda as 30 mais recentes)
  alteracoes.json             -> todas as comparações (nunca é apagado)
"""
from pathlib import Path
import json

CAMPOS = ["cli", "uf", "t", "stx", "tipo", "v", "al", "vend", "u", "m", "dt"]
# campos comparados (dt = data em que a proposta foi salva no CRM: só informativo, não conta como mudança)
COMPARAR = ["t", "stx", "tipo", "v", "al", "vend", "u"]
MAX_FOTOS = 30


def _num(x):
    try:
        return round(float(x or 0), 2)
    except Exception:
        return 0.0


def foto(props, itens, linhas, gerado):
    """props/itens/linhas no mesmo formato do D da Estimativa de Vendas."""
    P = {}
    for p in props:
        r = {k: p.get(k) for k in CAMPOS}
        r["v"] = _num(r["v"]); r["al"] = int(_num(r["al"])); r["u"] = bool(r["u"])
        r["m"] = r["m"] or ""
        P[p["id"]] = r
    I = {}
    for l in linhas:
        pid = props[l[0]]["id"]; c = str(itens[l[1]]["c"])
        d = I.setdefault(pid, {}); d[c] = round(d.get(c, 0) + float(l[2] or 0), 2)
    desc = {str(it["c"]): str(it.get("d") or it.get("n") or "") for it in itens}
    return {"gerado": gerado, "props": P, "itens": I, "desc": desc}


def comparar(a, b):
    """Lista de propostas que mudaram entre a foto a (anterior) e b (nova)."""
    desc = dict(a.get("desc", {})); desc.update(b.get("desc", {}))
    out = []
    for pid in list(b["props"]) + [x for x in a["props"] if x not in b["props"]]:
        pa, pb = a["props"].get(pid), b["props"].get(pid)
        ia, ib = a["itens"].get(pid, {}), b["itens"].get(pid, {})
        base = pb or pa
        r = {"id": pid, "cli": base["cli"], "uf": base["uf"], "vend": base.get("vend") or "", "t": base.get("t") or "",
             "dt": base.get("dt") or "", "va": pa["v"] if pa else None, "vb": pb["v"] if pb else None, "c": [], "it": []}
        if not pa:
            r["k"] = "nova"
        elif not pb:
            r["k"] = "removida"
        else:
            r["k"] = "alterada"
            for f in COMPARAR:
                x, y = pa.get(f), pb.get(f)
                if f == "u":
                    if x != y:
                        r["c"].append(["u", "Entra na demanda" if x else ("Fora: " + (pa.get("m") or "fora do cálculo")),
                                       "Entra na demanda" if y else ("Fora: " + (pb.get("m") or "fora do cálculo"))])
                elif (x or 0) != (y or 0) if f in ("v", "al") else (x or "") != (y or ""):
                    r["c"].append([f, x, y])
        for c in sorted(set(ia) | set(ib), key=lambda s: int(s) if s.isdigit() else 0):
            qa, qb = ia.get(c, 0), ib.get(c, 0)
            if abs(qa - qb) > 1e-6:
                r["it"].append([int(c) if c.isdigit() else c, desc.get(c, ""), qa, qb])
        if r["k"] != "alterada" or r["c"] or r["it"]:
            out.append(r)
    return out


def _nome_foto(gerado):
    # "07/12/2026 08:43" -> foto_2026-12-07_0843.json
    d, h = (gerado + " 00:00").split(" ")[:2]
    dd, mm, aa = d.split("/")
    return f"foto_{aa}-{mm}-{dd}_{h.replace(':', '')}.json"


def _ler(arq, padrao):
    try:
        return json.loads(Path(arq).read_text(encoding="utf-8"))
    except Exception:
        return padrao


def registrar(pasta, props, itens, linhas, gerado):
    """Faz a foto, compara com a anterior e devolve o histórico para o dash."""
    pasta = Path(pasta); pasta.mkdir(exist_ok=True)
    arq_alt = pasta / "alteracoes.json"
    hist = _ler(arq_alt, {"comparacoes": []})
    nova = foto(props, itens, linhas, gerado)
    fotos = sorted(pasta.glob("foto_*.json"))
    ant = _ler(fotos[-1], None) if fotos else None
    if ant is None:
        (pasta / _nome_foto(gerado)).write_text(json.dumps(nova, ensure_ascii=False), encoding="utf-8")
        print(f"  Alterações nas propostas: primeira foto guardada ({len(nova['props'])} propostas) - "
              "a comparação começa na próxima atualização")
    else:
        mud = comparar(ant, nova)
        if mud:
            (pasta / _nome_foto(gerado)).write_text(json.dumps(nova, ensure_ascii=False), encoding="utf-8")
            hist["comparacoes"].append({"de": ant["gerado"], "ate": gerado, "mud": mud})
            arq_alt.write_text(json.dumps(hist, ensure_ascii=False), encoding="utf-8")
            for f in sorted(pasta.glob("foto_*.json"))[:-MAX_FOTOS]:
                try: f.unlink()
                except Exception: pass
            print(f"  Alterações nas propostas: {len(mud)} propostas mudaram desde {ant['gerado']}")
        else:
            print(f"  Alterações nas propostas: nenhuma mudança desde {ant['gerado']}")
    fotos = sorted(pasta.glob("foto_*.json"))
    base = _ler(fotos[-1], {}).get("gerado", "") if fotos else ""
    return {"comps": hist["comparacoes"], "verif": gerado, "base": base}
