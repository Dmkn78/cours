"""Outil d'AUDIT - ne fait pas partie du projet VBA.

Rejoue la simulation du book en Python, sans rien reprendre du code VBA, pour
avoir des chiffres de reference independants (P&L, ecart de controle, nb de
rebalancements) et comparer quelques strategies / seuils de Delta Cash.

usage : python3 audit_moteur.py <donnees_marche.xlsx> <blotter.xlsx> [--etude]
"""
import sys, math, datetime as dt
import openpyxl

J_PAR_AN = 365.0


def N(x):
    return 0.5 * (1.0 + math.erf(x / math.sqrt(2.0)))


def n(x):
    return math.exp(-0.5 * x * x) / math.sqrt(2.0 * math.pi)


def bs(S, K, T, r, vol, typ):
    """prix, delta, gamma, vega (1 pt), theta (1 j), rho (1 %) - conventions du sujet"""
    s = 1 if typ.lower() == "call" else -1
    if T <= 0:
        prix = max(0.0, s * (S - K))
        delta = float(s) if s * (S - K) > 0 else 0.0
        return prix, delta, 0.0, 0.0, 0.0, 0.0
    d1 = (math.log(S / K) + (r + vol * vol / 2) * T) / (vol * math.sqrt(T))
    d2 = d1 - vol * math.sqrt(T)
    act = K * math.exp(-r * T)
    prix = s * (S * N(s * d1) - act * N(s * d2))
    delta = s * N(s * d1)
    gamma = n(d1) / (S * vol * math.sqrt(T))
    vega = S * n(d1) * math.sqrt(T) / 100
    theta = (-S * n(d1) * vol / (2 * math.sqrt(T)) - s * r * act * N(s * d2)) / J_PAR_AN
    rho = s * act * T * N(s * d2) / 100
    return prix, delta, gamma, vega, theta, rho


def charger_marche(path):
    """table par date : taux + spot/vol par ssj, trous reportes de la veille"""
    wb = openpyxl.load_workbook(path, data_only=True)
    spots = list(wb["Spots"].iter_rows(values_only=True))
    vols = list(wb["Vols"].iter_rows(values_only=True))
    taux = {r[0]: r[1] for r in list(wb["Taux"].iter_rows(values_only=True))[1:]}
    ssj = list(spots[0][1:])
    marche, prec = [], None
    for rs, rv in zip(spots[1:], vols[1:]):
        assert rs[0] == rv[0]
        ligne = {"date": rs[0], "taux": taux.get(rs[0]), "spot": {}, "vol": {}}
        if ligne["taux"] is None and prec:
            ligne["taux"] = prec["taux"]
        for k, t in enumerate(ssj):
            s, v = rs[1 + k], rv[1 + k]
            if s is None and prec:
                s = prec["spot"][t]
            if v is None and prec:
                v = prec["vol"][t]
            ligne["spot"][t], ligne["vol"][t] = s, v
        marche.append(ligne)
        prec = ligne
    return ssj, marche


def charger_blotter(path):
    rows = list(openpyxl.load_workbook(path, data_only=True)["Blotter"].iter_rows(values_only=True))
    return [dict(zip(rows[0], r)) for r in rows[1:]]


def simuler(ssj, marche, trades, debut, fin, strat, cout_bp, seuil=0.0):
    qte = {}          # qte restante par ID d'ouverture
    info = {}         # caracteristiques par ID d'ouverture
    prec = {}         # prix + grecques de la veille par ID
    hedge = {t: 0.0 for t in ssj}
    cash, valeur_veille, veille = 0.0, 0.0, None
    premier = min(t["Date_trade"] for t in trades)
    lignes, nb_rebal, frais_tot, ecart_max = [], 0, 0.0, 0.0
    direct, gamma_cash, montants, detail = [], [], [], []
    cumul = dict.fromkeys(["delta", "gamma", "vega", "theta", "rho", "resid", "couv", "frais", "portage"], 0.0)
    par_pf = {}
    for i, jour in enumerate(marche):
        d = jour["date"]
        if d < min(debut, premier) or d > fin:
            continue
        portage = pnl_couv = 0.0
        comp = dict.fromkeys(["delta", "gamma", "vega", "theta", "rho", "resid"], 0.0)
        if veille is not None:
            nbj = (d - veille["date"]).days
            portage = cash * (math.exp(veille["taux"] * nbj / J_PAR_AN) - 1)
            cash += portage
            pnl_couv = sum(hedge[t] * (jour["spot"][t] - veille["spot"][t]) for t in ssj)
            for idt, q in qte.items():
                if q == 0:
                    continue
                o = info[idt]
                t = o["Sous_jacent"]
                T = (o["Echeance"] - d).days / J_PAR_AN
                prix = bs(jour["spot"][t], o["Strike"], T, jour["taux"], jour["vol"][t], o["Type"])[0]
                p0, de, ga, ve, th, rh = prec[idt]
                dS = jour["spot"][t] - veille["spot"][t]
                c = {"delta": q * de * dS, "gamma": q * ga * dS * dS / 2,
                     "vega": q * ve * (jour["vol"][t] - veille["vol"][t]) * 100,
                     "theta": q * th * nbj, "rho": q * rh * (jour["taux"] - veille["taux"]) * 100}
                reel = q * (prix - p0)
                c["resid"] = reel - sum(c.values())
                for k2, v2 in c.items():
                    comp[k2] += v2
                    par_pf.setdefault(o["Portefeuille"], dict.fromkeys(comp, 0.0))[k2] += v2
        # echeances
        for idt, q in list(qte.items()):
            if q != 0 and info[idt]["Echeance"] == d:
                o = info[idt]
                payoff = bs(jour["spot"][o["Sous_jacent"]], o["Strike"], 0, 0, 0, o["Type"])[0]
                cash += q * payoff
                qte[idt] = 0.0
        # trades du jour
        for tr in trades:
            if tr["Date_trade"] != d:
                continue
            t = tr["Sous_jacent"]
            T = (tr["Echeance"] - d).days / J_PAR_AN
            prix = bs(jour["spot"][t], tr["Strike"], T, jour["taux"], jour["vol"][t], tr["Type"])[0]
            ecart = tr["Prime_cash"] + tr["Quantite"] * prix
            comp["resid"] += ecart
            par_pf.setdefault(tr["Portefeuille"], dict.fromkeys(comp, 0.0))["resid"] += ecart
            cash += tr["Prime_cash"]
            if tr["Nature"] == "Ouverture":
                qte[tr["ID"]] = tr["Quantite"]
                info[tr["ID"]] = tr
            else:
                qte[tr["ID_origine"]] += tr["Quantite"]
        # topo avant hedge
        val_opt, delta_ssj, gam_ssj = 0.0, dict.fromkeys(ssj, 0.0), {}
        for idt, q in qte.items():
            if q == 0:
                continue
            o = info[idt]
            t = o["Sous_jacent"]
            T = (o["Echeance"] - d).days / J_PAR_AN
            prec[idt] = bs(jour["spot"][t], o["Strike"], T, jour["taux"], jour["vol"][t], o["Type"])
            val_opt += q * prec[idt][0]
            delta_ssj[t] += q * prec[idt][1]
            gam_ssj[t] = gam_ssj.get(t, 0.0) + q * prec[idt][2] * jour["spot"][t] ** 2 / 100
        # couverture
        suivant = marche[i + 1]["date"] if i + 1 < len(marche) else None
        if suivant is not None:
            fin_sem = (suivant - dt.timedelta(days=suivant.weekday())) > (d - dt.timedelta(days=d.weekday()))
        else:
            fin_sem = d.weekday() == 4
        frais = 0.0
        for t in ssj:
            net = delta_ssj[t] + hedge[t]
            if strat == "Quotidienne":
                go = True
            elif strat == "Hebdomadaire":
                go = fin_sem
            else:
                go = abs(net * jour["spot"][t]) > seuil
            if go and net != 0:
                montant = -net * jour["spot"][t]
                f = abs(montant) * cout_bp / 10000
                cash += -montant - f
                hedge[t] -= net
                frais += f
                if d >= debut:
                    nb_rebal += 1
                    montants.append(abs(montant))
        valeur = cash + val_opt + sum(hedge[t] * jour["spot"][t] for t in ssj)
        if d >= debut:
            total = sum(comp.values()) + pnl_couv - frais + portage
            ecart_max = max(ecart_max, abs(total - (valeur - valeur_veille)))
            for k2 in comp:
                cumul[k2] += comp[k2]
            cumul["couv"] += pnl_couv; cumul["frais"] -= frais; cumul["portage"] += portage
            frais_tot += frais
            direct.append(comp["delta"] + pnl_couv)
            gamma_cash.append({t: gam_ssj.get(t, 0.0) for t in ssj})
            lignes.append((d, valeur - valeur_veille, valeur))
            detail.append({"date": d, "pnl": valeur - valeur_veille, **comp, "couv": pnl_couv, "frais": -frais, "portage": portage})
        valeur_veille, veille = valeur, jour
    pnls = [l[1] for l in lignes]
    moy = sum(pnls) / len(pnls)
    ecart_type = math.sqrt(sum((p - moy) ** 2 for p in pnls) / (len(pnls) - 1))
    md = sum(direct) / len(direct)
    std_dir = math.sqrt(sum((x - md) ** 2 for x in direct) / (len(direct) - 1))
    return {"detail": detail, "std_dir": std_dir, "cumul_dir": sum(direct), "gamma_cash": gamma_cash, "montants": montants, "valeur_finale": lignes[-1][2], "pnl": sum(pnls), "nb_jours": len(lignes), "nb_rebal": nb_rebal,
            "frais": frais_tot, "ecart_type_jour": ecart_type, "pire_jour": min(pnls), "ecart_ctrl_max": ecart_max,
            "cumul": cumul, "par_pf": par_pf, "cash": cash, "hedge": hedge,
            "delta_cash_final": {t: (delta_ssj[t] + hedge[t]) * jour["spot"][t] for t in ssj}}


if __name__ == "__main__":
    ssj, marche = charger_marche(sys.argv[1])
    trades = charger_blotter(sys.argv[2])
    debut, fin = dt.datetime(2026, 1, 2), dt.datetime(2026, 6, 30)
    r = simuler(ssj, marche, trades, debut, fin, "Quotidienne", 5)
    print("Quotidienne 5 bp :", {k: (round(v, 6) if isinstance(v, float) else v) for k, v in r.items() if k not in ("cumul", "par_pf", "hedge", "delta_cash_final", "gamma_cash", "montants", "detail")})
    print("  cumul :", {k: round(v, 2) for k, v in r["cumul"].items()})
    for pf, c in r["par_pf"].items():
        print("  ", pf, {k: round(v, 0) for k, v in c.items()})
    if "--etude" in sys.argv:
        print("\nstrategie;seuil;pnl;frais;nb_rebal;directionnel_cumule;ecart_type_directionnel;ecart_type_jour;pire_jour;ecart_ctrl_max")
        # ordre de grandeur du book : gamma cash (1 %) et rendement journalier par ssj
        r0 = simuler(ssj, marche, trades, debut, fin, "Quotidienne", 5)
        fen = [j for j in marche if debut <= j["date"] <= fin]
        print("ssj;gamma_cash_1pct_moyen_abs;rendement_jour_ecart_type;derive_delta_cash_1_jour;montant_median_rebal_quotidien")
        tot = 0.0
        for t in ssj:
            g = sum(abs(x[t]) for x in r0["gamma_cash"]) / len(r0["gamma_cash"])
            rdt = [fen[i]["spot"][t] / fen[i - 1]["spot"][t] - 1 for i in range(1, len(fen))]
            sig = math.sqrt(sum(x * x for x in rdt) / len(rdt))
            tot += g * sig * 100
            print(f"{t};{g:.0f};{sig:.4%};{g * sig * 100:.0f}")
        mt = sorted(r0["montants"])
        print(f"derive moyenne par ssj : {tot / len(ssj):.0f} EUR ; rebal quotidien : mediane {mt[len(mt) // 2]:.0f} EUR, 25 % sous {mt[len(mt) // 4]:.0f}, 75 % sous {mt[3 * len(mt) // 4]:.0f}, total traite {sum(mt):.0f}")
        for b in (25000, 50000, 100000, 150000, 200000):
            petits = [m for m in mt if m <= b]
            print(f"  tickets <= {b} : {len(petits)} sur {len(mt)} ({len(petits) / len(mt):.0%}), {sum(petits) / sum(mt):.1%} du montant traite")
        print()
        cas = [("Quotidienne", 0), ("Hebdomadaire", 0)] + [("Bande de delta", s) for s in (10000, 25000, 50000, 100000, 150000, 200000, 400000)]
        for strat, seuil in cas:
            r = simuler(ssj, marche, trades, debut, fin, strat, 5, seuil)
            print(f"{strat};{seuil};{r['pnl']:.0f};{r['frais']:.0f};{r['nb_rebal']};{r['cumul_dir']:.0f};{r['std_dir']:.0f};{r['ecart_type_jour']:.0f};{r['pire_jour']:.0f};{r['ecart_ctrl_max']:.2e}")
