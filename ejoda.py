# -*- coding: utf-8 -*-
"""ΥΠΟΛΟΓΙΣΜΟΣ ΔΙΚΑΣΤΙΚΩΝ ΕΞΟΔΩΝ — πρωτοβάθμια, έφεση, διανομή, έφεση διανομής.

Οι υπολογισμοί ακολουθούν τους τύπους των αρχείων Excel του Ιωάννη Χήνου:
  001 ΔΙΚΑΣΤΙΚΟ ΕΞΟΔΑ (v. 01.02/31.5.2025)
  002 ΔΙΚΑΣΤΙΚΟ ΕΞΟΔΑ (ΕΦΕΣΗ) (v. 01.03/31.5.2025)
  003 ΔΙΚΑΣΤΙΚΟ ΕΞΟΔΑ (ΔΙΑΝΟΜΗ) (v. 01.01/17-5-2024)

Κανόνας διπλοτύπου (παντού): συγκρίνεται με ΑΓΩΓΗ + ΠΡΟΤΑΣΕΙΣ (ενάγων), με ΕΦΕΣΗ + ΠΡΟΤΑΣΕΙΣ
(εκκαλών) ή με ΠΡΟΤΑΣΕΙΣ (εναγόμενος, εκκαλούμενος) και στο σύνολο μπαίνει μόνο το μεγαλύτερο.

Μερική νίκη (κανόνας Ι. Χήνου, 30.12.2026· διαφέρει από τα Excel):
  α) ένσημο: υπολογίζεται από την αρχή πάνω στο επιδικασθέν καταψηφιστικό (εργατικό ή όχι),
     αλλά ποτέ μεγαλύτερο από το ένσημο που καταβλήθηκε με την αγωγή
  β) ανελαστικά: ολόκληρα
  γ) διπλότυπο ολόκληρο, αν είναι μεγαλύτερο από ΑΓΩΓΗ + ΠΡΟΤΑΣΕΙΣ· αλλιώς ΑΓΩΓΗ + ΠΡΟΤΑΣΕΙΣ αναλογικά
  δ) λοιπά έξοδα: αναλογικά
  Τα έξοδα της έφεσης ακολουθούν τον ίδιο κανόνα: ανελαστικά ολόκληρα, διπλότυπο ολόκληρο αν είναι
  μεγαλύτερο από ΕΦΕΣΗ + ΠΡΟΤΑΣΕΙΣ (αλλιώς ΕΦΕΣΗ + ΠΡΟΤΑΣΕΙΣ αναλογικά), λοιπά αναλογικά.
  Ο ενάγων παίρνει τα έξοδα του εκκαλούντος ή του εκκαλουμένου, ανάλογα με το ποιος άσκησε την έφεση.
"""
import sys
import os
from decimal import Decimal, ROUND_HALF_UP

APP_TITLE = "ΥΠΟΛΟΓΙΣΜΟΣ ΔΙΚΑΣΤΙΚΩΝ ΕΞΟΔΩΝ"
APP_VERSION = "1.14"
APP_DATE = "01.01.2027 10:26"            # τελευταία ενημέρωση (φαίνεται στις Πληροφορίες)
# το σήμα του ζυγού (PNG 28×28) για τις Πληροφορίες
ZYGOS_PNG = (
    "iVBORw0KGgoAAAANSUhEUgAAABwAAAAcCAAAAABXZoBIAAACVElEQVQozzWQsUtbURTGf4Z7a7wE8iIhSDFDgggtjZCKkIBLaIuL"
    "Q12UDoUWaRcHl/wFBReHLqVQ6GLpUKRDi3RxkIAKDq0Vm6pQJBJSgj5i8gKPl/ju5dHhpWf44PDxffzOGZrL9UboEU4rzTDKU+GW"
    "ZTkIgiDwQz3m/yigHMEYA8IYQJxOIkECHpLhSBQhMKFQy6BBh0GJ6Asjqs18ynOvmvXdBate62jJVK2jUQIjYDWf7J/Qdtz1YtOp"
    "NVtT84+01B7LfuD7wfGKG/j+5dw7QKbWUnIABEJw8PmWESLWjUvQ1rKlPYAIgGe+uzvC4IakmaO8AhmaRrXdJz8REJKO76Q90KHp"
    "83ViBtsAXY0cdxudOeQgqUx19jpbEUBcoTMOJ+PoQZIzK98p/YbwM7ntdC2akiGQ4ds9eqkbGwCZ6YDdyuqwVpha6arPRAVA6fyJ"
    "HFaVaTWoPYuOEqV4aAAtkzUNthUb3HmQgxZ3em3i6ETflirGeXZgVoqCGOJ2ZbQL+b8SXHn0AIggqskcRGG+JgBrT2vP0xeOAgEf"
    "2aZ+uEl39368O1lysGaXIPf8LQIalXPLiW/A3gKMFoF6Kd4tVoFl/7Lg+kHgB2vloPCJcgEkUq1JypEEqWcP2wax+eGpDWprtaA0"
    "ide7GkQH8/L68fRIo76bsul6f1ZfNS7H0l+2pWZo5Q1gV7oUTw+3nF9H+z8uMpaz50lNWWAEXmqJFxtth2zl7uJic39dg1ZeTyAw"
    "CngPYI8BSC211Jr+0Fwu4d0APesGeq0k/Wg/0YFon5l/0XEStbZbdmAAAAAASUVORK5CYII=")


# ======================================================================
#   ΥΠΟΛΟΓΙΣΜΟΙ (ίδιοι με τα Excel)
# ======================================================================
def r2(x):
    """ROUND(x;2) του Excel (μισό προς τα πάνω, μακριά από το μηδέν)."""
    return float(Decimal(repr(float(x))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# κλίμακα άρθρου 63 Ν. 4194/2013: (από, έως, συντελεστής)
KLIMAKA = [(0, 200000, 0.02), (200000, 750000, 0.015), (750000, 1500000, 0.01),
           (1500000, 3000000, 0.005), (3000000, 6000000, 0.003), (6000000, 12000000, 0.002),
           (12000000, 25000000, 0.001), (25000000, None, 0.0005)]
KLIMAKA_LBL = ["0 - 200.000", "200.001 - 750.000", "750.001 - 1.500.000", "1.500.001 - 3.000.000",
               "3.000.001 - 6.000.000", "6.000.001 - 12.000.000", "12.000.001 - 25.000.000", "25.000.001 - ∞"]


def klimaka(d5):
    """Q6..Q13 και Q16 (ΣΥΝΟΛΟ) της ανάλυσης."""
    q = [
        r2(200000 * 2 / 100 if d5 > 200000 else d5 * 2 / 100),
        r2((550000 * 1.5 / 100 if d5 > 750000 else (d5 - 200000) * 1.5 / 100) if d5 > 200000 else 0),
        r2((750000 * 1 / 100 if d5 > 1500000 else (d5 - 750000) * 1 / 100) if d5 > 750000 else 0),
        r2((1500000 * 0.5 / 100 if d5 > 3000000 else (d5 - 1500000) * 0.5 / 100) if d5 > 1500000 else 0),
        r2((3000000 * 0.3 / 100 if d5 > 6000000 else (d5 - 3000000) * 0.3 / 100) if d5 > 3000000 else 0),
        r2((6000000 * 0.2 / 100 if d5 > 12000000 else (d5 - 6000000) * 0.2 / 100) if d5 > 6000000 else 0),
        r2((13000000 * 0.1 / 100 if d5 > 25000000 else (d5 - 12000000) * 0.1 / 100) if d5 > 12000000 else 0),
        r2((d5 - 25000000) * 0.05 / 100 if d5 > 25000000 else 0),
    ]
    return q, sum(q)


# εργατικά, άρθρο 71 ΕισΝΚΠολΔ: ποσό χωρίς ένσημο
ORIO_NEO = 30000.0       # από 16-9-2024 (άρθρα 50 και 120 Ν. 5134/2024)
ORIO_PALIO = 20000.0     # πριν: το όριο της καθ' ύλην αρμοδιότητας του ειρηνοδικείου


def ensimo(katapsifistiko, ergatiko=False, palio=False):
    """ΔΙΚΑΣΤΙΚΟ ΕΝΣΗΜΟ (φύλλο ΒΗΜΑ 1 / ΒΗΜΑ 2 της έφεσης)."""
    e3 = katapsifistiko
    if ergatiko:
        # εργατικό: 4‰ με αφαίρεση 120 € (4‰ × 30.000 €), ή 80 € (4‰ × 20.000 €) με το παλιό όριο
        e5 = r2(max(0.0, e3 * 0.004 - (ORIO_PALIO if palio else ORIO_NEO) * 0.004))
    else:
        e5 = r2(e3 * 0.008)
    e7 = r2(e5 * 30 / 100)          # ΤΑΧΔΙΚ
    e9 = e5 + e7                    # ΑΓΩΓΟΣΗΜΟ
    e14 = r2(e5 * 2.4 / 100)        # ΧΑΡΤΟΣΗΜΟ
    return {"ens": e5, "taxdik": e7, "agogosimo": e9, "xartosimo": e14, "synolo": e9 + e14}


def exoda(d3, d4, pistotikoi, ens, d13, d14, d15, d27, d28, d29, d9=0.0, d25=0.0, with_half=True):
    """ΕΞΟΔΑ ενάγοντος / εναγομένου (φύλλο ΒΗΜΑ 2, ή ΒΗΜΑ 3 της έφεσης με τα έξοδα έφεσης d9/d25)."""
    d5 = d3 + d4
    q, q16 = klimaka(d5)
    d10 = r2(q16 * 50 / 100 if (with_half and pistotikoi) else q16)     # ΑΓΩΓΗ
    d11 = r2(d10 * 50 / 100)                                             # ΠΡΟΤΑΣΕΙΣ
    d12 = ens                                                            # ΕΝΣΗΜΟ
    if d13 > d10 + d11:
        d17 = d12 + d13 + d14 + d15 + d9
    else:
        d17 = d10 + d11 + d12 + d14 + d15 + d9
    d26 = d10                                                            # ΠΡΟΤΑΣΕΙΣ εναγομένου
    d31 = (d27 + d28 + d29 + d25) if d27 > d26 else (d26 + d28 + d29 + d25)
    return {"d3": d3, "d4": d4, "d5": d5, "q": q, "q16": q16, "d9": d9, "d10": d10, "d11": d11, "d12": d12,
            "d13": d13, "d14": d14, "d15": d15, "d17": d17, "d25": d25, "d26": d26,
            "d27": d27, "d28": d28, "d29": d29, "d31": d31}


def epidikasthen(e3, e4, x, ergatiko=False, ef=None, palio=False):
    """ΕΞΟΔΑ ΕΝΑΓΟΝΤΟΣ ΣΕ ΠΕΡΙΠΤΩΣΗ ΝΙΚΗΣ (φύλλο ΒΗΜΑ 3 / ΒΗΜΑ 4 της έφεσης).

    ef: τα έξοδα έφεσης του ενάγοντος από την efesi_diadikou (μόνο στην καρτέλα ΕΦΕΣΗ)."""
    e5 = e3 + e4
    # α) ένσημο επί του επιδικασθέντος, με όριο αυτό που καταβλήθηκε στην αρχή
    ens = min(ensimo(e3, ergatiko, palio)["synolo"], x["d12"])
    anel = x["d14"] + (ef["anel"] if ef else 0.0)         # β) ανελαστικά, ολόκληρα
    if x["d5"] == 0:
        return {"e5": e5, "ens": ens, "anel": anel, "amoivi": None, "amoivi_ef": None, "loipa": None, "e11": None}
    pos = e5 / x["d5"]                                   # μέθοδος των τριών

    def megalytero(diplotypo, plires):                   # γ) διπλότυπο ολόκληρο ή αμοιβή αναλογικά
        return diplotypo if diplotypo > plires else r2(pos * plires)
    amoivi = megalytero(x["d13"], x["d10"] + x["d11"])   # ΑΓΩΓΗ + ΠΡΟΤΑΣΕΙΣ
    amoivi_ef = megalytero(ef["dipl"], ef["amoivi"]) if ef else 0.0    # ΕΦΕΣΗ + ΠΡΟΤΑΣΕΙΣ
    loipa = r2(pos * (x["d15"] + (ef["loipa"] if ef else 0.0)))      # δ)
    return {"e5": e5, "ens": ens, "anel": anel, "amoivi": amoivi, "amoivi_ef": amoivi_ef, "loipa": loipa,
            "e11": ens + anel + amoivi + amoivi_ef + loipa}


def elegxos_epidikasthentos(e3, e4, d3, d4):
    """Το επιδικασθέν (καταψηφιστικό, αναγνωριστικό) δεν ξεπερνά το αντίστοιχο ποσό της αγωγής.

    Επιστρέφει (λάθος στο καταψηφιστικό, λάθος στο αναγνωριστικό)."""
    return e3 > d3 + 0.005, e4 > d4 + 0.005


def efesi_ekkalon(d5, pistotikoi, d13, d14, d15, d27, d28, d29, efesi=0.0):
    """ΕΚΚΑΛΩΝ / ΕΚΚΑΛΟΥΜΕΝΟΣ (φύλλο ΒΗΜΑ 1 της έφεσης)."""
    q, q16 = klimaka(d5)
    d10 = r2(q16 * 50 / 100 * 1 if pistotikoi else q16 * 1)              # ΠΡΟΤΑΣΕΙΣ εκκαλούντος
    d17 = max(d13, efesi + d10) + d14 + d15                              # διπλότυπο ή ΕΦΕΣΗ + ΠΡΟΤΑΣΕΙΣ
    d26 = d10
    d31 = (d27 + d28 + d29) if d27 > d26 else (d26 + d28 + d29)
    return {"d5": d5, "q": q, "q16": q16, "efesi": efesi, "d10": d10, "d13": d13, "d14": d14, "d15": d15, "d17": d17,
            "d26": d26, "d27": d27, "d28": d28, "d29": d29, "d31": d31}


def efesi_diadikou(y, ekkalon):
    """Τα έξοδα έφεσης ενός διαδίκου: του εκκαλούντος ή του εκκαλουμένου."""
    if ekkalon:
        return {"amoivi": y["efesi"] + y["d10"], "dipl": y["d13"], "anel": y["d14"], "loipa": y["d15"], "synolo": y["d17"]}
    return {"amoivi": y["d26"], "dipl": y["d27"], "anel": y["d28"], "loipa": y["d29"], "synolo": y["d31"]}


def ekkatharisi(a5, f5, c13, a17, f17):
    """ΕΚΚΑΘΑΡΙΣΗ (φύλλο ΒΗΜΑ 3 της διανομής)."""
    c9 = a5 + f5
    if c13 == 0:
        return {"c9": c9, "a21": None, "f21": None, "a26": None, "f26": None}
    a21 = r2(c9 * a17 / c13)
    f21 = r2(c9 * f17 / c13)
    return {"c9": c9, "a21": a21, "f21": f21, "a26": a5 - a21, "f26": f5 - f21}


# ======================================================================
#   ΑΡΙΘΜΟΙ (ελληνική μορφή 1.234,56)
# ======================================================================
def parse_num(s):
    s = (s or "").strip().replace("€", "").replace(" ", "").replace("\u00a0", "")
    if not s:
        return 0.0
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    elif "." in s and len(s.split(".")[1]) == 3:
        s = s.replace(".", "")                       # 1.000 = χίλια
    try:
        return float(s)
    except ValueError:
        return None


def fmt(x, dec=2):
    if x is None:
        return "—"
    s = "{:,.{d}f}".format(r2(x) if dec == 2 else x, d=dec)
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


# ======================================================================
#   ΓΡΑΦΙΚΟ ΠΕΡΙΒΑΛΛΟΝ
# ======================================================================
def main():
    import tkinter as tk
    from tkinter import ttk, messagebox
    import tempfile
    import webbrowser
    import html as _html

    BG = "#F5F5DC"
    BLUE = "#1f3c88"
    RED = "#c00000"
    FAM = "Segoe UI"

    root = tk.Tk()
    root.title(APP_TITLE)
    root.configure(bg=BG)
    try:
        base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
        ico = os.path.join(base, "zygos.ico")
        if os.path.isfile(ico):
            root.iconbitmap(ico)
    except Exception:
        pass
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    root.geometry("%dx%d+%d+%d" % (min(1180, sw - 60), min(860, sh - 80), 20, 10))

    st = ttk.Style(root)
    try:
        st.theme_use("clam")
    except Exception:
        pass
    st.configure("TNotebook", background=BG, borderwidth=0)
    st.configure("TNotebook.Tab", font=(FAM, 12, "bold"), padding=(18, 8))
    st.map("TNotebook.Tab", background=[("selected", BLUE)], foreground=[("selected", "white")])
    st.configure("TFrame", background=BG)
    st.configure("TCheckbutton", background=BG, font=(FAM, 10))

    # ---------- κεφαλίδα ----------
    head = tk.Frame(root, bg=BLUE)
    head.pack(fill="x")
    tk.Label(head, text="⚖  " + APP_TITLE, bg=BLUE, fg="white", font=(FAM, 15, "bold"), pady=8, padx=12).pack(side="left")
    hb = tk.Frame(head, bg=BLUE)
    hb.pack(side="right", padx=8)

    nb = ttk.Notebook(root)
    nb.pack(fill="both", expand=True, padx=6, pady=6)

    # ---------- βοηθητικά για τις καρτέλες ----------
    META_EXAFANISI = ("ΕΞΟΔΑ ΜΕΤΑ ΤΗΝ ΕΞΑΦΑΝΙΣΗ ΤΗΣ ΑΠΟΦΑΣΗΣ\n"
                      "(ΕΞΟΔΑ ΕΚΔΙΚΑΣΗΣ ΤΗΣ ΑΓΩΓΗΣ)")

    class Page:
        def __init__(self, title):
            outer = ttk.Frame(nb)
            nb.add(outer, text=title)
            cv = tk.Canvas(outer, bg=BG, highlightthickness=0)
            sb = ttk.Scrollbar(outer, orient="vertical", command=cv.yview)
            self.body = tk.Frame(cv, bg=BG)
            self.body.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
            cv.create_window((0, 0), window=self.body, anchor="nw")
            cv.configure(yscrollcommand=sb.set)
            cv.pack(side="left", fill="both", expand=True)
            sb.pack(side="right", fill="y")
            self.cv = cv
            self.title = title
            self.vars = {}       # όνομα -> StringVar
            self.checks = {}     # όνομα -> BooleanVar
            self.outs = {}       # όνομα -> Label
            self.entries = []
            self.entry_name = {}  # Entry -> όνομα
            self.items = {}       # όνομα -> [(αιτία, ποσό), ...] για τα ανελαστικά / λοιπά έξοδα
            self.recalc = lambda: None
            self.report = lambda: ""
            self.warn = ""

        def section(self, title, sub=""):
            f = tk.LabelFrame(self.body, text="  " + title + "  ", bg=BG, fg=RED, font=(FAM, 12, "bold"),
                              bd=2, relief="groove", padx=12, pady=8)
            f.pack(fill="x", padx=10, pady=(10, 2), anchor="n")
            if sub:
                tk.Label(f, text=sub, bg=BG, fg="#555", font=(FAM, 9, "italic"), justify="left").grid(
                    row=0, column=0, columnspan=6, sticky="w", pady=(0, 6))
            return f

        def banner(self, text):
            """Επικεφαλίδα ανάμεσα στα βήματα."""
            tk.Label(self.body, text=text, bg=BLUE, fg="white", font=(FAM, 12, "bold"), justify="center",
                     padx=12, pady=8).pack(fill="x", padx=10, pady=(18, 2))

        def inp(self, parent, row, label, name, col=0, hint="", multi=False):
            tk.Label(parent, text=label, bg=BG, font=(FAM, 10, "bold")).grid(row=row, column=col, sticky="w", padx=(0, 8), pady=2)
            v = tk.StringVar()
            e = tk.Entry(parent, textvariable=v, width=16, justify="right", font=(FAM, 11), bg="#fffef0",
                         relief="solid", bd=1)
            e.grid(row=row, column=col + 1, sticky="w", pady=2)
            self.entry_name[e] = name
            if multi:
                # ποσά με αιτία: ανοίγει παράθυρο με πίνακα «Αιτία — Ποσό» και γράφεται εδώ το άθροισμα
                self.items[name] = []
                e.config(state="readonly", readonlybackground="#fffef0", cursor="hand2")
                hint = hint or "πατήστε για ανάλυση"
                opener = lambda _e=None, n=name, lb=label: (items_dialog(self, n, lb), "break")[1]
                e.bind("<Button-1>", opener)
                e.bind("<Return>", opener)
                e.bind("<space>", opener)
                tk.Label(parent, text=hint, bg=BG, fg="#777", font=(FAM, 8)).grid(row=row, column=col + 2, sticky="w", padx=6)
                v.trace_add("write", lambda *a: self.recalc())
                self.vars[name] = v
                self.entries.append(e)
                return e
            if hint:
                tk.Label(parent, text=hint, bg=BG, fg="#777", font=(FAM, 8)).grid(row=row, column=col + 2, sticky="w", padx=6)
            v.trace_add("write", lambda *a: self.recalc())

            def norm(_e, v=v):
                x = parse_num(v.get())
                if x is not None and v.get().strip():
                    v.set(fmt(x))
            e.bind("<FocusOut>", norm)
            e.bind("<Return>", lambda _e: e.tk_focusNext().focus_set())
            self.vars[name] = v
            self.entries.append(e)
            return e

        def out(self, parent, row, label, name, col=0, big=False, color="#000"):
            tk.Label(parent, text=label, bg=BG, font=(FAM, 11 if big else 10, "bold" if big else "normal"),
                     fg=color).grid(row=row, column=col, sticky="w", padx=(0, 8), pady=2)
            lb = tk.Label(parent, text="0,00", bg="#eef2fa" if not big else "#dfe7f7", width=16, anchor="e",
                          font=(FAM, 12 if big else 11, "bold" if big else "normal"), fg=color, relief="flat", padx=6)
            lb.grid(row=row, column=col + 1, sticky="w", pady=2)
            self.outs[name] = lb
            return lb

        def chk(self, parent, row, label, name, col=0, colspan=3):
            v = tk.BooleanVar(value=False)
            c = tk.Checkbutton(parent, text=label, variable=v, bg=BG, activebackground=BG, font=(FAM, 10),
                               command=lambda: self.recalc(), justify="left", wraplength=520, anchor="w")
            c.grid(row=row, column=col, columnspan=colspan, sticky="w", pady=3)
            self.checks[name] = v
            return c

        def num(self, name):
            x = parse_num(self.vars[name].get())
            if x is None:
                self.bad = True
                return 0.0
            return x

        def put(self, name, x):
            self.outs[name].config(text=fmt(x))

        def clear(self):
            for k in self.items:
                self.items[k] = []
            for v in self.vars.values():
                v.set("")
            for v in self.checks.values():
                v.set(False)
            self.recalc()

    def klimaka_box(parent, page, prefix, col=4, row=0):
        f = tk.Frame(parent, bg=BG)
        f.grid(row=row, column=col, rowspan=8, sticky="ne", padx=(30, 0))
        tk.Label(f, text="ΑΝΑΛΥΣΗ (άρθρο 63 Ν. 4194/2013)", bg=BG, fg=BLUE, font=(FAM, 9, "bold")).grid(row=0, column=0, columnspan=3, sticky="w")
        for i, (lbl, k) in enumerate(zip(KLIMAKA_LBL, KLIMAKA)):
            tk.Label(f, text=lbl, bg=BG, font=(FAM, 9), anchor="w", width=22).grid(row=i + 1, column=0, sticky="w")
            tk.Label(f, text=("%g%%" % (k[2] * 100)).replace(".", ","), bg=BG, font=(FAM, 9), width=6).grid(row=i + 1, column=1)
            lb = tk.Label(f, text="0,00", bg="#eef2fa", font=(FAM, 9), width=12, anchor="e")
            lb.grid(row=i + 1, column=2, sticky="e", pady=1)
            page.outs["%s_q%d" % (prefix, i)] = lb
        tk.Label(f, text="ΣΥΝΟΛΟ", bg=BG, font=(FAM, 9, "bold")).grid(row=10, column=0, sticky="w")
        lb = tk.Label(f, text="0,00", bg="#dfe7f7", font=(FAM, 9, "bold"), width=12, anchor="e")
        lb.grid(row=10, column=2, sticky="e", pady=2)
        page.outs["%s_q16" % prefix] = lb

    def put_klimaka(page, prefix, x):
        for i, v in enumerate(x["q"]):
            page.put("%s_q%d" % (prefix, i), v)
        page.put("%s_q16" % prefix, x["q16"])

    PIST = ("ΠΙΣΤΩΤΙΚΟΙ ΤΙΤΛΟΙ (50%): ανακοίνωση δίκης με προσεπίκληση σε παρέμβαση, ανακοπή κατά επιταγής, "
            "τριτανακοπή, ανακοπή κατά δήλωσης σε κατάσχεση, ανακοπή κατά συντηρητικού μέτρου, παρατηρήσεις "
            "ενώπιον του συμβολαιογράφου ως προς τη σύνταξη του πίνακα, ανακοπή κατά πίνακα κατάταξης")
    ANEL = "ΑΝΕΛΑΣΤΙΚΑ ΕΞΟΔΑ\nΈξοδα που είναι απαραίτητα για τη διεξαγωγή της δίκης, όπως π.χ.: επιδόσεις, πραγματογνωμοσύνες κ.τ.λ."

    def items_dialog(page, name, label):
        """Παράθυρο «Αιτία — Ποσό»: πολλά ποσά που αθροίζονται στο πεδίο."""
        top = tk.Toplevel(root)
        top.title(label)
        top.configure(bg=BG)
        top.transient(root)
        top.grab_set()
        tk.Label(top, text=label, bg=BG, fg=RED, font=(FAM, 13, "bold")).pack(anchor="w", padx=14, pady=(10, 2))
        tk.Label(top, text="Γράψτε μία αιτία και ένα ποσό σε κάθε γραμμή· το άθροισμα μεταφέρεται στο πεδίο.",
                 bg=BG, fg="#555", font=(FAM, 9)).pack(anchor="w", padx=14)
        box = tk.Frame(top, bg=BG)
        box.pack(fill="both", expand=True, padx=14, pady=8)
        tk.Label(box, text="ΑΙΤΙΑ", bg=BG, font=(FAM, 10, "bold")).grid(row=0, column=0, sticky="w")
        tk.Label(box, text="ΠΟΣΟ", bg=BG, font=(FAM, 10, "bold")).grid(row=0, column=1, sticky="e")
        rows = []
        total = tk.Label(top, text="", bg=BG, fg=BLUE, font=(FAM, 12, "bold"))

        def upd(*_a):
            s = 0.0
            for rv, av, _w in rows:
                x = parse_num(av.get())
                s += x or 0.0
            total.config(text="ΣΥΝΟΛΟ:  " + fmt(s))

        def add(reason="", amount=""):
            rv, av = tk.StringVar(value=reason), tk.StringVar(value=amount)
            i = len(rows) + 1
            er = tk.Entry(box, textvariable=rv, width=40, font=(FAM, 11), bg="#fffef0", relief="solid", bd=1)
            ea = tk.Entry(box, textvariable=av, width=14, font=(FAM, 11), bg="#fffef0", relief="solid", bd=1, justify="right")
            bx = tk.Button(box, text="✕", font=(FAM, 9), relief="flat", bg=BG, fg=RED, cursor="hand2")
            er.grid(row=i, column=0, sticky="we", pady=2, padx=(0, 6))
            ea.grid(row=i, column=1, sticky="e", pady=2)
            bx.grid(row=i, column=2, padx=4)
            item = (rv, av, (er, ea, bx))
            rows.append(item)
            av.trace_add("write", upd)

            def delete():
                for w in item[2]:
                    w.destroy()
                rows.remove(item)
                upd()
            bx.config(command=delete)

            def norm(_e):
                x = parse_num(av.get())
                if x is not None and av.get().strip():
                    av.set(fmt(x))
            ea.bind("<FocusOut>", norm)

            def nxt(_e, ea=ea):
                norm(None)
                if rows and rows[-1][2][1] is ea:
                    add()
                    rows[-1][2][0].focus_set()
                else:
                    ea.tk_focusNext().focus_set()
                return "break"
            ea.bind("<Return>", nxt)
            er.bind("<Return>", lambda _e: (ea.focus_set(), "break")[1])
            upd()
            return er

        for reason, amount in page.items.get(name, []):
            add(reason, fmt(amount))
        first = add()
        if len(rows) > 1:
            rows[0][2][0].focus_set()
        else:
            first.focus_set()
        bar2 = tk.Frame(top, bg=BG)
        tk.Button(bar2, text="＋ Νέα γραμμή", command=lambda: add().focus_set(), font=(FAM, 10)).pack(side="left")
        total.pack(anchor="e", padx=14)

        def ok(_e=None):
            lst = []
            for rv, av, _w in rows:
                x = parse_num(av.get())
                if x is None:
                    messagebox.showwarning(label, "Το ποσό «%s» δεν είναι αριθμός." % av.get(), parent=top)
                    return
                if x or rv.get().strip():
                    lst.append((rv.get().strip(), x))
            page.items[name] = lst
            s = sum(x for _r, x in lst)
            page.vars[name].set(fmt(s) if lst else "")
            top.destroy()
        tk.Button(bar2, text="Άκυρο", command=top.destroy, font=(FAM, 10), width=10).pack(side="right", padx=(6, 0))
        tk.Button(bar2, text="OK", command=ok, font=(FAM, 10, "bold"), width=10, bg=BLUE, fg="white").pack(side="right")
        bar2.pack(fill="x", padx=14, pady=(6, 12))
        top.bind("<Escape>", lambda _e: top.destroy())
        top.bind("<Control-Return>", ok)
        top.update_idletasks()
        x = root.winfo_rootx() + (root.winfo_width() - top.winfo_width()) // 2
        y = root.winfo_rooty() + 80
        top.geometry("+%d+%d" % (max(0, x), max(0, y)))

    def ensimo_section(p, title, katap_label="ΚΑΤΑΨΗΦΙΣΤΙΚΟ", ergatiko=True, prefix="e"):
        f = p.section(title)
        p.inp(f, 1, katap_label, prefix + "_kat")
        if ergatiko:
            p.chk(f, 1, "ΕΡΓΑΤΙΚΟ", prefix + "_erg", col=2, colspan=2)
            p.c_palio = p.chk(f, 2, "ΠΡΙΝ ΤΙΣ 16-9-2024 (όριο 20.000 €)", prefix + "_palio", col=2, colspan=2)
        p.out(f, 2, "Ένσημο (8‰)", prefix + "_ens")
        p.lb_ens = f.grid_slaves(row=2, column=0)[0]
        p.out(f, 3, "+ ΤΑΧΔΙΚ (30%)", prefix + "_tax")
        p.out(f, 4, "= ΑΓΩΓΟΣΗΜΟ", prefix + "_agog")
        p.out(f, 5, "ΧΑΡΤΟΣΗΜΟ (2,4%)", prefix + "_xart")
        p.out(f, 6, "ΣΥΝΟΛΟ ΕΝΣΗΜΟΥ", prefix + "_syn", big=True, color=BLUE)
        return f

    def ergatiko(p, prefix):
        """(εργατικό, παλιό όριο)· ενημερώνει την επιλογή του ορίου και την ετικέτα του ενσήμου."""
        erg = p.checks[prefix + "_erg"].get()
        palio = erg and p.checks[prefix + "_palio"].get()
        p.c_palio.config(state="normal" if erg else "disabled")
        p.lb_ens.config(text="Ένσημο (4‰ άνω των %s)" % ("20.000" if palio else "30.000") if erg else "Ένσημο (8‰)")
        return erg, palio

    def put_ensimo(p, prefix, e):
        p.put(prefix + "_ens", e["ens"]); p.put(prefix + "_tax", e["taxdik"]); p.put(prefix + "_agog", e["agogosimo"])
        p.put(prefix + "_xart", e["xartosimo"]); p.put(prefix + "_syn", e["synolo"])

    def exoda_section(p, title, prefix, anagn=True, pist=True, efesi_rows=False, plaintiff="ΕΝΑΓΩΝ", defendant="ΕΝΑΓΟΜΕΝΟΣ",
                      first_label="ΑΓΩΓΗ", base_label=None, base_input=False):
        f = p.section(title)
        r = 1
        if base_input:
            p.inp(f, r, base_label, prefix + "_d5"); r += 1
        elif base_label:
            p.out(f, r, base_label, prefix + "_d3"); r += 1
        else:
            p.out(f, r, "ΚΑΤΑΨΗΦΙΣΤΙΚΟ", prefix + "_d3"); r += 1
            if anagn:
                p.inp(f, r, "ΑΝΑΓΝΩΡΙΣΤΙΚΟ", prefix + "_d4"); r += 1
            p.out(f, r, "ΣΥΝΟΛΙΚΟ ΠΟΣΟ", prefix + "_d5"); r += 1
        if pist:
            p.chk(f, r, PIST, prefix + "_pist", colspan=3); r += 1
        tk.Label(f, text=plaintiff, bg=BG, fg=RED, font=(FAM, 11, "bold")).grid(row=r, column=0, sticky="w", pady=(8, 2))
        if efesi_rows:                                   # ποιος άσκησε την έφεση: False = ο ενάγων (εκκαλών)
            v = tk.BooleanVar(value=False)
            p.checks[prefix + "_ekkaloumenos"] = v
            for col, (t, val) in enumerate((("ΕΚΚΑΛΩΝ", False), ("ΕΚΚΑΛΟΥΜΕΝΟΣ", True))):
                tk.Radiobutton(f, text=t, variable=v, value=val, bg=BG, activebackground=BG, font=(FAM, 10, "bold"),
                               command=lambda: p.recalc()).grid(row=r, column=col + 1, sticky="w", pady=(8, 2))
        r += 1
        if efesi_rows:
            p.out(f, r, "ΕΞΟΔΑ ΕΦΕΣΗΣ", prefix + "_d9"); r += 1
        if first_label != "ΑΓΩΓΗ":
            p.inp(f, r, "ΕΦΕΣΗ", prefix + "_efesi", hint="προστίθεται στις προτάσεις"); r += 1
        p.out(f, r, first_label, prefix + "_d10"); r += 1
        if first_label == "ΑΓΩΓΗ":
            p.out(f, r, "ΠΡΟΤΑΣΕΙΣ (50%)", prefix + "_d11"); r += 1
            p.out(f, r, "ΕΝΣΗΜΟ", prefix + "_d12"); r += 1
        p.inp(f, r, "ΔΙΠΛΟΤΥΠΟ / ΑΠΟΔΕΙΞΗ", prefix + "_d13"); r += 1
        p.inp(f, r, "ΑΝΕΛΑΣΤΙΚΑ ΕΞΟΔΑ", prefix + "_d14", multi=True); r += 1
        p.inp(f, r, "ΛΟΙΠΑ ΕΞΟΔΑ", prefix + "_d15", multi=True); r += 1
        p.out(f, r, "ΣΥΝΟΛΟ " + plaintiff, prefix + "_d17", big=True, color=BLUE); r += 1
        tk.Label(f, text=defendant, bg=BG, fg=RED, font=(FAM, 11, "bold")).grid(row=r, column=0, sticky="w", pady=(10, 2))
        if efesi_rows:
            p.role = tk.Label(f, text="", bg=BG, font=(FAM, 10, "bold"))
            p.role.grid(row=r, column=1, sticky="w", pady=(10, 2))
        r += 1
        if efesi_rows:
            p.out(f, r, "ΕΞΟΔΑ ΕΦΕΣΗΣ", prefix + "_d25"); r += 1
        p.out(f, r, "ΠΡΟΤΑΣΕΙΣ", prefix + "_d26"); r += 1
        p.inp(f, r, "ΔΙΠΛΟΤΥΠΟ / ΑΠΟΔΕΙΞΗ", prefix + "_d27"); r += 1
        p.inp(f, r, "ΑΝΕΛΑΣΤΙΚΑ ΕΞΟΔΑ", prefix + "_d28", multi=True); r += 1
        p.inp(f, r, "ΛΟΙΠΑ ΕΞΟΔΑ", prefix + "_d29", multi=True); r += 1
        p.out(f, r, "ΣΥΝΟΛΟ " + defendant, prefix + "_d31", big=True, color=BLUE); r += 1
        klimaka_box(f, p, prefix, col=4, row=1)
        tk.Label(f, text=ANEL, bg="#ffff66", fg="#000", font=(FAM, 10, "bold"), justify="left", wraplength=300,
                 padx=10, pady=8, relief="solid", bd=1).grid(row=9, column=4, rowspan=5, sticky="nw", padx=(30, 0), pady=(6, 0))
        return f

    def put_exoda(p, prefix, x, show_d5=True):
        for k in ("d3", "d5", "d9", "d10", "d11", "d12", "d17", "d25", "d26", "d31"):
            if prefix + "_" + k in p.outs and k in x:
                p.put(prefix + "_" + k, x[k])
        put_klimaka(p, prefix, x)

    def nike_section(p, title, prefix, efesi=False):
        f = p.section(title, "ΕΞΟΔΑ ΕΝΑΓΟΝΤΟΣ ΣΕ ΠΕΡΙΠΤΩΣΗ ΝΙΚΗΣ (αναλογικά με το επιδικασθέν)")
        tk.Label(f, text="ΕΠΙΔΙΚΑΣΘΕΝ", bg=BG, fg=BLUE, font=(FAM, 10, "bold")).grid(row=1, column=1, sticky="w")
        p.inp(f, 2, "ΚΑΤΑΨΗΦΙΣΤΙΚΟ", prefix + "_e3")
        p.inp(f, 3, "ΑΝΑΓΝΩΡΙΣΤΙΚΟ", prefix + "_e4")
        p.out(f, 4, "ΣΥΝΟΛΟ", prefix + "_e5")
        p.out(f, 5, "ΕΝΣΗΜΟ (επί του επιδικασθέντος)", prefix + "_ens")
        p.out(f, 6, "ΑΝΕΛΑΣΤΙΚΑ ΕΞΟΔΑ (ολόκληρα" + (", και της έφεσης)" if efesi else ")"), prefix + "_anel")
        p.out(f, 7, "ΑΓΩΓΗ + ΠΡΟΤΑΣΕΙΣ αναλογικά, ή ΔΙΠΛΟΤΥΠΟ", prefix + "_amoivi")
        if efesi:
            p.out(f, 8, "ΕΦΕΣΗ + ΠΡΟΤΑΣΕΙΣ αναλογικά, ή ΔΙΠΛΟΤΥΠΟ", prefix + "_amoivi_ef")
            p.lb_ef = f.grid_slaves(row=8, column=0)[0]
        p.out(f, 9, "ΛΟΙΠΑ ΕΞΟΔΑ (αναλογικά" + (", και της έφεσης)" if efesi else ")"), prefix + "_loipa")
        p.out(f, 10, "ΕΞΟΔΑ ΕΝΑΓΟΝΤΟΣ ΣΕ ΠΕΡΙΠΤΩΣΗ ΝΙΚΗΣ", prefix + "_e11", big=True, color=RED)
        return f

    def put_nike(p, prefix, n, x):
        lathos = elegxos_epidikasthentos(p.num(prefix + "_e3"), p.num(prefix + "_e4"), x["d3"], x["d4"])
        for e, name in p.entry_name.items():
            for k, bad in zip(("_e3", "_e4"), lathos):
                if name == prefix + k:
                    e.config(bg="#d32f2f" if bad else "#fffef0", fg="white" if bad else "black",
                             insertbackground="white" if bad else "black")
        names = [t for t, bad in zip(("καταψηφιστικό", "αναγνωριστικό"), lathos) if bad]
        p.warn = ("Το επιδικασθέν %s είναι μεγαλύτερο από το ποσό της αγωγής." % " και ".join(names)) if names else ""
        if names:                                        # κανένα ποσό δεν βγαίνει όσο υπάρχει λάθος
            n = dict(n, ens=None, anel=None, amoivi=None, amoivi_ef=None, loipa=None)
        for k in ("e5", "ens", "anel", "amoivi", "amoivi_ef", "loipa", "e11"):
            if prefix + "_" + k in p.outs:
                p.put(prefix + "_" + k, n[k])
        if names:
            p.outs[prefix + "_e11"].config(text="ΛΑΘΟΣ")

    def ekkath_section(p, title, prefix):
        f = p.section(title)
        p.out(f, 1, "ΕΞΟΔΑ ΕΝΑΓΟΝΤΟΣ", prefix + "_a5")
        p.out(f, 2, "ΕΞΟΔΑ ΕΝΑΓΟΜΕΝΟΥ", prefix + "_f5")
        p.out(f, 3, "ΣΥΝΟΛΟ ΕΞΟΔΩΝ", prefix + "_c9", big=True, color=BLUE)
        p.e_mer = p.inp(f, 4, "ΣΥΝΟΛΟ ΜΕΡΙΔΙΩΝ", prefix + "_c13")
        p.lb_mer = tk.Label(f, text="", bg=BG, fg=RED, font=(FAM, 10, "bold"))
        p.lb_mer.grid(row=4, column=2, sticky="w", padx=6)
        p.inp(f, 5, "ΜΕΡΙΔΙΑ ΕΝΑΓΟΝΤΟΣ", prefix + "_a17")
        p.inp(f, 6, "ΜΕΡΙΔΙΑ ΕΝΑΓΟΜΕΝΟΥ", prefix + "_f17")
        p.out(f, 7, "ΟΦΕΙΛΟΜΕΝΑ ΕΞΟΔΑ ΕΝΑΓΟΝΤΟΣ", prefix + "_a21")
        p.out(f, 8, "ΟΦΕΙΛΟΜΕΝΑ ΕΞΟΔΑ ΕΝΑΓΟΜΕΝΟΥ", prefix + "_f21")
        p.out(f, 9, "ΥΠΟΛΟΙΠΟ ΕΝΑΓΟΝΤΟΣ", prefix + "_a26", big=True, color=RED)
        p.out(f, 10, "ΥΠΟΛΟΙΠΟ ΕΝΑΓΟΜΕΝΟΥ", prefix + "_f26", big=True, color=RED)

    def put_ekkath(p, prefix, x):
        k = ekkatharisi(x["d17"], x["d31"], p.num(prefix + "_c13"), p.num(prefix + "_a17"), p.num(prefix + "_f17"))
        p.put(prefix + "_a5", x["d17"])
        p.put(prefix + "_f5", x["d31"])
        for kk in ("c9", "a21", "f21", "a26", "f26"):
            p.put(prefix + "_" + kk, k[kk])
        # επισήμανση όταν μερίδια ενάγοντος + εναγομένου ≠ σύνολο μεριδίων (ο υπολογισμός συνεχίζεται)
        names = [prefix + n for n in ("_c13", "_a17", "_f17")]
        synolo, eng, engm = [p.num(n) for n in names]
        filled = all(p.vars[n].get().strip() for n in names)
        diafora = eng + engm - synolo
        lathos = abs(diafora) > 0.005 if filled else (synolo > 0 and diafora > 0.005)
        p.e_mer.config(bg="#d32f2f" if lathos else "#fffef0", fg="white" if lathos else "black",
                       insertbackground="white" if lathos else "black")
        p.lb_mer.config(text="⚠ άθροισμα διαδίκων: %s (διαφορά %s%s)" % (
            fmt(eng + engm), "+" if diafora > 0 else "", fmt(diafora)) if lathos else "")
        p.warn = "Τα μερίδια ενάγοντος και εναγομένου δεν συμφωνούν με το σύνολο μεριδίων." if lathos else ""
        return k

    def elegxos_antikeimenou(p, name, poso, antikeimeno):
        """Κοκκινίζει το ποσό της αγωγής όταν ξεπερνά το αντικείμενο της έφεσης· ο υπολογισμός συνεχίζεται."""
        yperv = poso > antikeimeno + 0.005
        p.outs[name].config(bg="#d32f2f" if yperv else "#eef2fa", fg="white" if yperv else "#000")
        return yperv

    # ================== ΚΑΡΤΕΛΑ 1: ΠΡΩΤΟΒΑΘΜΙΑ ==================
    p1 = Page("  ΔΙΚΑΣΤΙΚΑ ΕΞΟΔΑ  ")
    ensimo_section(p1, "ΒΗΜΑ 1 — ΔΙΚΑΣΤΙΚΟ ΕΝΣΗΜΟ", prefix="a")
    exoda_section(p1, "ΒΗΜΑ 2 — ΕΞΟΔΑ", "b")
    nike_section(p1, "ΒΗΜΑ 3 — ΕΠΙΔΙΚΑΣΘΕΝ", "c")

    def calc1():
        p1.bad = False
        erg, palio = ergatiko(p1, "a")
        e = ensimo(p1.num("a_kat"), erg, palio)
        put_ensimo(p1, "a", e)
        x = exoda(p1.num("a_kat"), p1.num("b_d4"), p1.checks["b_pist"].get(), e["synolo"],
                  p1.num("b_d13"), p1.num("b_d14"), p1.num("b_d15"), p1.num("b_d27"), p1.num("b_d28"), p1.num("b_d29"))
        put_exoda(p1, "b", x)
        n = epidikasthen(p1.num("c_e3"), p1.num("c_e4"), x, erg, palio=palio)
        put_nike(p1, "c", n, x)
        p1.last = (e, x, n)
        status(p1)
    p1.recalc = calc1

    # ================== ΚΑΡΤΕΛΑ 2: ΕΦΕΣΗ ==================
    p2 = Page("  ΕΦΕΣΗ  ")
    exoda_section(p2, "ΒΗΜΑ 1 — ΕΞΟΔΑ ΕΦΕΣΗΣ", "f", plaintiff="ΕΚΚΑΛΩΝ", defendant="ΕΚΚΑΛΟΥΜΕΝΟΣ",
                  first_label="ΠΡΟΤΑΣΕΙΣ", base_label="ΑΝΤΙΚΕΙΜΕΝΟ", base_input=True)
    p2.banner(META_EXAFANISI)
    ensimo_section(p2, "ΒΗΜΑ 2 — ΔΙΚΑΣΤΙΚΟ ΕΝΣΗΜΟ", prefix="g")
    exoda_section(p2, "ΒΗΜΑ 3 — ΕΞΟΔΑ (με τα έξοδα της έφεσης)", "h", efesi_rows=True)
    nike_section(p2, "ΒΗΜΑ 4 — ΕΠΙΔΙΚΑΣΘΕΝ", "k", efesi=True)

    def calc2():
        p2.bad = False
        y = efesi_ekkalon(p2.num("f_d5"), p2.checks["f_pist"].get(), p2.num("f_d13"), p2.num("f_d14"), p2.num("f_d15"),
                          p2.num("f_d27"), p2.num("f_d28"), p2.num("f_d29"), efesi=p2.num("f_efesi"))
        ekkalon = not p2.checks["h_ekkaloumenos"].get()  # ο ενάγων είναι ο εκκαλών;
        ef_eng, ef_engm = efesi_diadikou(y, ekkalon), efesi_diadikou(y, not ekkalon)
        p2.role.config(text="ΕΚΚΑΛΟΥΜΕΝΟΣ" if ekkalon else "ΕΚΚΑΛΩΝ")
        p2.lb_ef.config(text=("ΕΦΕΣΗ + ΠΡΟΤΑΣΕΙΣ" if ekkalon else "ΠΡΟΤΑΣΕΙΣ ΕΦΕΣΗΣ") + " αναλογικά, ή ΔΙΠΛΟΤΥΠΟ")
        for k in ("d10", "d17", "d26", "d31"):
            p2.put("f_" + k, y[k])
        put_klimaka(p2, "f", y)
        erg, palio = ergatiko(p2, "g")
        e = ensimo(p2.num("g_kat"), erg, palio)
        put_ensimo(p2, "g", e)
        x = exoda(p2.num("g_kat"), p2.num("h_d4"), p2.checks["h_pist"].get(), e["synolo"],
                  p2.num("h_d13"), p2.num("h_d14"), p2.num("h_d15"), p2.num("h_d27"), p2.num("h_d28"), p2.num("h_d29"),
                  d9=ef_eng["synolo"], d25=ef_engm["synolo"])
        put_exoda(p2, "h", x)
        n = epidikasthen(p2.num("k_e3"), p2.num("k_e4"), x, erg, ef=ef_eng, palio=palio)
        put_nike(p2, "k", n, x)
        # το ποσό της αγωγής δεν ξεπερνά το αντικείμενο της έφεσης: μόνο προειδοποίηση, ο υπολογισμός συνεχίζεται
        if elegxos_antikeimenou(p2, "h_d5", x["d5"], y["d5"]):
            p2.warn = "Το συνολικό ποσό (βήμα 3) είναι μεγαλύτερο από το αντικείμενο της έφεσης." + (
                "  " + p2.warn if p2.warn else "")
        p2.last = (y, e, x, n)
        status(p2)
    p2.recalc = calc2

    # ================== ΚΑΡΤΕΛΑ 3: ΔΙΑΝΟΜΗ ==================
    p3 = Page("  ΔΙΑΝΟΜΗ  ")
    ensimo_section(p3, "ΒΗΜΑ 1 — ΔΙΚΑΣΤΙΚΟ ΕΝΣΗΜΟ", katap_label="ΑΝΤΙΚΕΙΜΕΝΟ", ergatiko=False, prefix="m")
    exoda_section(p3, "ΒΗΜΑ 2 — ΕΞΟΔΑ", "n", anagn=False, pist=False, base_label="ΑΝΤΙΚΕΙΜΕΝΟ")
    ekkath_section(p3, "ΒΗΜΑ 3 — ΕΚΚΑΘΑΡΙΣΗ", "o")

    def calc3():
        p3.bad = False
        e = ensimo(p3.num("m_kat"), False)
        put_ensimo(p3, "m", e)
        x = exoda(p3.num("m_kat"), 0.0, False, e["synolo"], p3.num("n_d13"), p3.num("n_d14"), p3.num("n_d15"),
                  p3.num("n_d27"), p3.num("n_d28"), p3.num("n_d29"), with_half=False)
        put_exoda(p3, "n", x)
        k = put_ekkath(p3, "o", x)
        p3.last = (e, x, k)
        status(p3)
    p3.recalc = calc3

    # ================== ΚΑΡΤΕΛΑ 4: ΕΦΕΣΗ ΔΙΑΝΟΜΗΣ ==================
    p4 = Page("  ΕΦΕΣΗ ΔΙΑΝΟΜΗΣ  ")
    exoda_section(p4, "ΒΗΜΑ 1 — ΕΞΟΔΑ ΕΦΕΣΗΣ", "r", pist=False, plaintiff="ΕΚΚΑΛΩΝ", defendant="ΕΚΚΑΛΟΥΜΕΝΟΣ",
                  first_label="ΠΡΟΤΑΣΕΙΣ", base_label="ΑΝΤΙΚΕΙΜΕΝΟ ΕΦΕΣΗΣ", base_input=True)
    p4.banner(META_EXAFANISI)
    ensimo_section(p4, "ΒΗΜΑ 2 — ΔΙΚΑΣΤΙΚΟ ΕΝΣΗΜΟ", katap_label="ΑΝΤΙΚΕΙΜΕΝΟ", ergatiko=False, prefix="s")
    exoda_section(p4, "ΒΗΜΑ 3 — ΕΞΟΔΑ (με τα έξοδα της έφεσης)", "t", anagn=False, pist=False, efesi_rows=True,
                  base_label="ΑΝΤΙΚΕΙΜΕΝΟ")
    ekkath_section(p4, "ΒΗΜΑ 4 — ΕΚΚΑΘΑΡΙΣΗ (με τα έξοδα της έφεσης)", "u")

    def calc4():
        p4.bad = False
        y = efesi_ekkalon(p4.num("r_d5"), False, p4.num("r_d13"), p4.num("r_d14"), p4.num("r_d15"),
                          p4.num("r_d27"), p4.num("r_d28"), p4.num("r_d29"), efesi=p4.num("r_efesi"))
        for k in ("d10", "d17", "d26", "d31"):
            p4.put("r_" + k, y[k])
        put_klimaka(p4, "r", y)
        ekkalon = not p4.checks["t_ekkaloumenos"].get()  # ο ενάγων είναι ο εκκαλών;
        ef_eng, ef_engm = efesi_diadikou(y, ekkalon), efesi_diadikou(y, not ekkalon)
        p4.role.config(text="ΕΚΚΑΛΟΥΜΕΝΟΣ" if ekkalon else "ΕΚΚΑΛΩΝ")
        e = ensimo(p4.num("s_kat"), False)
        put_ensimo(p4, "s", e)
        x = exoda(p4.num("s_kat"), 0.0, False, e["synolo"], p4.num("t_d13"), p4.num("t_d14"), p4.num("t_d15"),
                  p4.num("t_d27"), p4.num("t_d28"), p4.num("t_d29"),
                  d9=ef_eng["synolo"], d25=ef_engm["synolo"], with_half=False)
        put_exoda(p4, "t", x)
        k = put_ekkath(p4, "u", x)
        if elegxos_antikeimenou(p4, "t_d3", x["d3"], y["d5"]):
            p4.warn = "Το αντικείμενο (βήμα 3) είναι μεγαλύτερο από το αντικείμενο της έφεσης." + (
                "  " + p4.warn if p4.warn else "")
        p4.last = (y, e, x, k)
        status(p4)
    p4.recalc = calc4

    pages = [p1, p2, p3, p4]

    # ---------- κάτω μπάρα ----------
    bar = tk.Frame(root, bg=BG)
    bar.pack(fill="x", padx=8, pady=(0, 6))
    msg = tk.Label(bar, text="", bg=BG, fg=RED, font=(FAM, 9))
    msg.pack(side="left")

    def status(p):
        if nb.index("current") == pages.index(p):
            msg.config(text="⚠ Κάποιο ποσό δεν είναι αριθμός· μετράει ως 0." if p.bad else
                       "⚠ " + p.warn if p.warn else
                       "Γράψτε τα ποσά στα λευκά πεδία· οι υπολογισμοί γίνονται αμέσως (π.χ. 12.500,50).")

    def cur():
        return pages[nb.index("current")]

    def do_clear():
        if messagebox.askyesno(APP_TITLE, "Καθαρισμός όλων των πεδίων της καρτέλας «%s»;" % cur().title.strip(), parent=root):
            cur().clear()

    def do_print():
        p = cur()
        h = ["<html><head><meta charset='utf-8'><title>%s</title><style>body{font-family:Segoe UI,Arial;font-size:12px;margin:24px}"
             "h1{color:#1f3c88;font-size:18px;margin:0 0 4px}h2{color:#c00000;font-size:14px;margin:16px 0 4px;border-bottom:1px solid #ccc}"
             "td{padding:2px 12px 2px 0;vertical-align:top}td.n{text-align:right;font-weight:600}</style></head><body>" % APP_TITLE,
             "<h1>%s — %s</h1>" % (APP_TITLE, _html.escape(p.title.strip()))]
        for c in p.body.winfo_children():
            if isinstance(c, tk.Label):                  # επικεφαλίδα ανάμεσα στα βήματα
                h.append("<h1 style='font-size:14px;text-align:center;border:1px solid #1f3c88;padding:5px;margin:16px 0 0'>%s</h1>"
                         % _html.escape(c.cget("text")).replace("\n", "<br>"))
            if not isinstance(c, tk.LabelFrame):
                continue
            h.append("<h2>%s</h2><table>" % _html.escape(c.cget("text").strip()))
            grid = {}
            for g in c.grid_slaves():
                if isinstance(g, tk.Frame):
                    continue
                gi = g.grid_info()
                grid.setdefault(int(gi["row"]), {})[int(gi["column"])] = g
            for r in sorted(grid):
                cells = []
                for col in sorted(grid[r]):
                    g = grid[r][col]
                    if isinstance(g, tk.Entry):
                        cells.append(("n", g.get() or "0,00"))
                    elif isinstance(g, tk.Checkbutton):
                        on = any(str(v) == str(g.cget("variable")) and v.get() for v in p.checks.values())
                        cells.append(("", ("☑ " if on else "☐ ") + g.cget("text")))
                    elif isinstance(g, tk.Radiobutton):
                        on = any(str(v) == str(g.cget("variable")) and v.get() == bool(int(g.cget("value"))) for v in p.checks.values())
                        cells.append(("", ("☑ " if on else "☐ ") + g.cget("text")))
                    else:
                        t = g.cget("text")
                        cells.append(("n" if g.cget("bg") in ("#eef2fa", "#dfe7f7", "#d32f2f") else "", t))
                h.append("<tr>" + "".join("<td class='%s'>%s</td>" % (k, _html.escape(str(t))) for k, t in cells) + "</tr>")
                for col in sorted(grid[r]):
                    g = grid[r][col]
                    nm = p.entry_name.get(g) if isinstance(g, tk.Entry) else None
                    for reason, amount in (p.items.get(nm) or []):
                        h.append("<tr><td style='padding-left:22px;color:#555'>– %s</td><td class='n' style='font-weight:400;color:#555'>%s</td></tr>"
                                 % (_html.escape(reason or "—"), fmt(amount)))
            h.append("</table>")
        h.append("<script>window.print()</script></body></html>")
        fn = os.path.join(tempfile.gettempdir(), "ypologismos_exodon.html")
        with open(fn, "w", encoding="utf-8") as fo:
            fo.write("".join(h))
        webbrowser.open("file:///" + fn.replace("\\", "/"))

    def do_info():
        W = "#fbfbfb"
        top = tk.Toplevel(root)
        top.title("Πληροφορίες")
        top.configure(bg=W)
        top.transient(root)
        box = tk.Frame(top, bg=W, padx=12, pady=12)
        box.pack(fill="both", expand=True)

        def line(parent, text, url=None, size=11, color="#000"):
            lb = tk.Label(parent, text=text, bg=W, fg="#0b57a4" if url else color, padx=0, pady=0, bd=0,
                          font=(FAM, size, "underline") if url else (FAM, size), cursor="hand2" if url else "")
            if url:
                lb.bind("<Button-1>", lambda _e: webbrowser.open(url))
            return lb
        for text, url, gap in (("© ΙΩΑΝΝΗΣ ΧΗΝΟΣ", None, 0), ("Εφέτης", None, 0),
                               ("Επικοινωνία", None, 38), ("info@polykodikas.gr", "mailto:info@polykodikas.gr", 0),
                               ("ΙΣΤΟΤΟΠΟΣ", None, 20), ("www.polykodikas.gr", "https://www.polykodikas.gr", 0)):
            line(box, text, url).pack(anchor="w", pady=(gap, 0))
        tk.Frame(box, bg="black", height=9, width=640).pack(fill="x", pady=(24, 6))
        line(box, "Έκδοση %s · Τελευταία ενημέρωση: %s" % (APP_VERSION, APP_DATE), size=9, color="#444").pack(anchor="w")
        row = tk.Frame(box, bg=W)
        row.pack(anchor="w", pady=(2, 0))
        try:
            top.img = tk.PhotoImage(master=top, data=ZYGOS_PNG)
            tk.Label(row, image=top.img, bg=W, bd=0).pack(side="left", padx=(0, 6))
        except tk.TclError:
            pass
        line(row, "powered by ", size=9, color="#444").pack(side="left")
        line(row, "https://dikastis.blogspot.com/", "https://dikastis.blogspot.com/", size=9).pack(side="left")
        top.resizable(False, False)
        top.bind("<Escape>", lambda _e: top.destroy())
        top.update_idletasks()
        top.geometry("+%d+%d" % (max(0, root.winfo_rootx() + (root.winfo_width() - top.winfo_reqwidth()) // 2),
                                 max(0, root.winfo_rooty() + 100)))
        top.grab_set()
        top.focus_set()

    for txt, cmd in (("🖨 Εκτύπωση", do_print), ("✕ Καθαρισμός", do_clear), ("ℹ Πληροφορίες", do_info)):
        tk.Button(hb, text=txt, command=cmd, font=(FAM, 10), bg="white", relief="flat", padx=10, pady=3).pack(side="left", padx=3, pady=6)

    nb.bind("<<NotebookTabChanged>>", lambda e: cur().recalc())

    # ροδέλα ποντικιού στην τρέχουσα καρτέλα
    def wheel(e):
        cur().cv.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units")
    root.bind_all("<MouseWheel>", wheel)

    for p in pages:
        p.recalc()
    p1.entries[0].focus_set()
    root.mainloop()


if __name__ == "__main__":
    main()
