import os
import random
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure

try:
    import openpyxl
except ImportError:
    openpyxl = None


def vzorec(hodnota: float, x: float) -> float:
    """Výpočtový vzorec nad hodnotou poľa s využitím čísla x."""
    return round(x * hodnota + 10.0, 2)


class Aplikacia:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Zadanie 2 – Pole, tabuľka, vzorec a graf (Python 3.12)")
        self.root.geometry("1280x780")
        self.root.minsize(1080, 680)

        # Jemná, čistá paleta
        self.bg_app = "#F6F8FC"
        self.bg_card = "#FFFFFF"
        self.bg_subtle = "#EEF2F7"
        self.border_soft = "#E2E8F0"
        self.fg_text = "#0F172A"
        self.fg_muted = "#64748B"
        self.accent = "#3B82F6"
        self.accent_hover = "#2563EB"
        self.secondary_line = "#F97316"
        self.sorted_line = "#8B5CF6"

        self.root.configure(bg=self.bg_app)

        self.povodne_hodnoty: list[float] = []
        self.zoradene_hodnoty: list[float] = []
        self.vypocitane_hodnoty: list[float] = []
        self.statistiky: dict[str, float | int | str] = {}

        self._nastav_styl()
        self._vytvor_rozhranie()
        self.generuj_nove_hodnoty()

    def _nastav_styl(self) -> None:
        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")

        style.configure(".", font=("Segoe UI", 10), foreground=self.fg_text)
        style.configure("App.TFrame", background=self.bg_app)

        # Čisté karty bez hrubej čiary
        style.configure("Card.TFrame", background=self.bg_card)
        style.configure("Metric.TFrame", background=self.bg_subtle)

        style.configure(
            "Title.TLabel",
            background=self.bg_app,
            foreground=self.fg_text,
            font=("Segoe UI", 16, "bold"),
        )
        style.configure(
            "Subtitle.TLabel",
            background=self.bg_app,
            foreground=self.fg_muted,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Section.TLabel",
            background=self.bg_card,
            foreground=self.fg_text,
            font=("Segoe UI", 10, "bold"),
        )
        style.configure(
            "Label.TLabel",
            background=self.bg_card,
            foreground=self.fg_text,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Muted.TLabel",
            background=self.bg_card,
            foreground=self.fg_muted,
            font=("Segoe UI", 9),
        )
        style.configure(
            "MetricTitle.TLabel",
            background=self.bg_subtle,
            foreground=self.fg_muted,
            font=("Segoe UI", 8, "bold"),
        )
        style.configure(
            "MetricValue.TLabel",
            background=self.bg_subtle,
            foreground=self.fg_text,
            font=("Segoe UI", 11, "bold"),
        )
        style.configure(
            "MetricAccent.TLabel",
            background=self.bg_subtle,
            foreground=self.accent_hover,
            font=("Segoe UI", 11, "bold"),
        )

        # Vstupné polia
        style.configure(
            "Clean.TEntry",
            fieldbackground=self.bg_subtle,
            foreground=self.fg_text,
            bordercolor=self.border_soft,
            lightcolor=self.border_soft,
            darkcolor=self.border_soft,
            padding=(6, 4),
        )

        # Tlačidlá
        style.configure(
            "Accent.TButton",
            background=self.accent,
            foreground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            padding=(14, 7),
            borderwidth=0,
        )
        style.map(
            "Accent.TButton",
            background=[("active", self.accent_hover), ("pressed", self.accent_hover)],
        )

        style.configure(
            "Soft.TButton",
            background=self.bg_subtle,
            foreground=self.fg_text,
            font=("Segoe UI", 9),
            padding=(11, 7),
            borderwidth=0,
        )
        style.map(
            "Soft.TButton",
            background=[("active", "#DCE4F0"), ("pressed", "#DCE4F0")],
        )

        style.configure(
            "Clean.TCheckbutton",
            background=self.bg_card,
            foreground=self.fg_text,
            font=("Segoe UI", 9),
        )

        # Tabuľka
        style.configure(
            "Clean.Treeview",
            background=self.bg_card,
            fieldbackground=self.bg_card,
            foreground=self.fg_text,
            rowheight=28,
            borderwidth=0,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Clean.Treeview.Heading",
            background=self.bg_subtle,
            foreground=self.fg_muted,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padding=(6, 7),
        )
        style.map(
            "Clean.Treeview.Heading",
            background=[("active", "#DCE4F0")],
        )
        style.map(
            "Clean.Treeview",
            background=[("selected", "#DBEAFE")],
            foreground=[("selected", self.fg_text)],
        )

    def _vytvor_rozhranie(self) -> None:
        platno = ttk.Frame(self.root, style="App.TFrame", padding=(18, 14))
        platno.pack(fill=tk.BOTH, expand=True)

        # Hlavička
        hlavicka = ttk.Frame(platno, style="App.TFrame")
        hlavicka.pack(fill=tk.X, pady=(0, 12))

        ttk.Label(
            hlavicka,
            text="Analýza číselného poľa a graf",
            style="Title.TLabel",
        ).pack(anchor="w")
        ttk.Label(
            hlavicka,
            text="Zadanie 2 · Python 3.12 · Porovnanie pôvodných a vypočítaných hodnôt",
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(2, 0))

        # Horná karta: ovládanie
        karta_panel = ttk.Frame(platno, style="Card.TFrame", padding=14)
        karta_panel.pack(fill=tk.X, pady=(0, 12))

        riadok_hlavny = ttk.Frame(karta_panel, style="Card.TFrame")
        riadok_hlavny.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(
            riadok_hlavny,
            text="Číslo x  (y = x · hodnota + 10):",
            style="Section.TLabel",
        ).pack(side=tk.LEFT)

        self.vstup_x = ttk.Entry(riadok_hlavny, width=9, style="Clean.TEntry")
        self.vstup_x.insert(0, "1.5")
        self.vstup_x.pack(side=tk.LEFT, padx=(8, 12))
        self.vstup_x.bind("<Return>", lambda _e: self.prepocitaj_vsetko())

        ttk.Button(
            riadok_hlavny,
            text="Prepočítať",
            style="Accent.TButton",
            command=self.prepocitaj_vsetko,
        ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Button(
            riadok_hlavny,
            text="Nové hodnoty",
            style="Soft.TButton",
            command=self.generuj_nove_hodnoty,
        ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Button(
            riadok_hlavny,
            text="Exportovať .xlsx",
            style="Soft.TButton",
            command=self.exportuj_do_excelu,
        ).pack(side=tk.LEFT)

        riadok_parametre = ttk.Frame(karta_panel, style="Card.TFrame")
        riadok_parametre.pack(fill=tk.X)

        ttk.Label(riadok_parametre, text="Počet (min. 50):", style="Muted.TLabel").pack(
            side=tk.LEFT
        )
        self.vstup_pocet = ttk.Entry(riadok_parametre, width=6, style="Clean.TEntry")
        self.vstup_pocet.insert(0, "60")
        self.vstup_pocet.pack(side=tk.LEFT, padx=(6, 14))

        ttk.Label(riadok_parametre, text="Od:", style="Muted.TLabel").pack(side=tk.LEFT)
        self.vstup_od = ttk.Entry(riadok_parametre, width=7, style="Clean.TEntry")
        self.vstup_od.insert(0, "-10")
        self.vstup_od.pack(side=tk.LEFT, padx=(6, 10))

        ttk.Label(riadok_parametre, text="Do:", style="Muted.TLabel").pack(side=tk.LEFT)
        self.vstup_do = ttk.Entry(riadok_parametre, width=7, style="Clean.TEntry")
        self.vstup_do.insert(0, "40")
        self.vstup_do.pack(side=tk.LEFT, padx=(6, 16))

        ttk.Label(riadok_parametre, text="Zoradenie:", style="Muted.TLabel").pack(
            side=tk.LEFT
        )
        self.smer_zoradenia = ttk.Combobox(
            riadok_parametre,
            values=["vzostupne", "zostupne"],
            state="readonly",
            width=11,
        )
        self.smer_zoradenia.set("vzostupne")
        self.smer_zoradenia.pack(side=tk.LEFT, padx=(6, 16))
        self.smer_zoradenia.bind(
            "<<ComboboxSelected>>", lambda _e: self.prepocitaj_vsetko()
        )

        self.zobrazit_zoradene_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            riadok_parametre,
            text="Zobraziť zoradené v grafe",
            style="Clean.TCheckbutton",
            variable=self.zobrazit_zoradene_var,
            command=self.prepocitaj_vsetko,
        ).pack(side=tk.LEFT)

        # Riadok mini-kariet so štatistikou a výsledkom pre x
        panel_metrik = ttk.Frame(platno, style="App.TFrame")
        panel_metrik.pack(fill=tk.X, pady=(0, 12))
        panel_metrik.columnconfigure((0, 1, 2, 3, 4), weight=1, uniform="metrics")

        self.lbl_pocet_val = self._vytvor_metriku(
            panel_metrik, 0, "POČET HODNÔT", "60", accent=False
        )
        self.lbl_min_val = self._vytvor_metriku(
            panel_metrik, 1, "MINIMUM (PÔVODNÉ)", "—", accent=False
        )
        self.lbl_max_val = self._vytvor_metriku(
            panel_metrik, 2, "MAXIMUM (PÔVODNÉ)", "—", accent=False
        )
        self.lbl_priemer_val = self._vytvor_metriku(
            panel_metrik, 3, "PRIEMER (PÔVODNÉ)", "—", accent=False
        )
        self.lbl_x_val = self._vytvor_metriku(
            panel_metrik, 4, "VÝSLEDOK PRE X", "—", accent=True
        )

        # Hlavná plocha: graf vľavo, tabuľka vpravo
        obsah = ttk.Frame(platno, style="App.TFrame")
        obsah.pack(fill=tk.BOTH, expand=True)

        karta_graf = ttk.Frame(obsah, style="Card.TFrame", padding=14)
        karta_graf.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 12))

        ttk.Label(
            karta_graf,
            text="Porovnanie pôvodných a vypočítaných hodnôt",
            style="Section.TLabel",
        ).pack(anchor="w", pady=(0, 8))

        self.fig = Figure(figsize=(7.2, 4.8), dpi=100, facecolor=self.bg_card)
        self.ax = self.fig.add_subplot(111)
        self.canvas = FigureCanvasTkAgg(self.fig, master=karta_graf)
        self.canvas.get_tk_widget().configure(bg=self.bg_card)
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

        karta_tabulka = ttk.Frame(obsah, style="Card.TFrame", padding=14)
        karta_tabulka.pack(side=tk.RIGHT, fill=tk.BOTH)

        ttk.Label(
            karta_tabulka,
            text="Tabuľka hodnôt",
            style="Section.TLabel",
        ).pack(anchor="w", pady=(0, 8))

        kontajner_tabulky = ttk.Frame(karta_tabulka, style="Card.TFrame")
        kontajner_tabulky.pack(fill=tk.BOTH, expand=True)

        stlpce = ("poradie", "povodne", "vypocitane", "zoradene")
        self.tabulka = ttk.Treeview(
            kontajner_tabulky,
            columns=stlpce,
            show="headings",
            style="Clean.Treeview",
            height=18,
        )
        self.tabulka.heading("poradie", text="Č.")
        self.tabulka.heading("povodne", text="Pôvodná")
        self.tabulka.heading("vypocitane", text="Vypočítaná")
        self.tabulka.heading("zoradene", text="Zoradená")

        self.tabulka.column("poradie", width=44, anchor=tk.CENTER)
        self.tabulka.column("povodne", width=102, anchor=tk.E)
        self.tabulka.column("vypocitane", width=108, anchor=tk.E)
        self.tabulka.column("zoradene", width=116, anchor=tk.E)

        self.tabulka.tag_configure("parny", background="#FFFFFF")
        self.tabulka.tag_configure("neparny", background="#F8FAFC")

        posuvnik = ttk.Scrollbar(
            kontajner_tabulky, orient=tk.VERTICAL, command=self.tabulka.yview
        )
        self.tabulka.configure(yscrollcommand=posuvnik.set)

        self.tabulka.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        posuvnik.pack(side=tk.RIGHT, fill=tk.Y)

    def _vytvor_metriku(
        self,
        parent: ttk.Frame,
        stlpec: int,
        nadpis: str,
        hodnota: str,
        accent: bool,
    ) -> ttk.Label:
        pad_x = (0, 8) if stlpec < 4 else (0, 0)
        karta = ttk.Frame(parent, style="Metric.TFrame", padding=(12, 9))
        karta.grid(row=0, column=stlpec, sticky="nsew", padx=pad_x)

        ttk.Label(karta, text=nadpis, style="MetricTitle.TLabel").pack(anchor="w")
        lbl = ttk.Label(
            karta,
            text=hodnota,
            style="MetricAccent.TLabel" if accent else "MetricValue.TLabel",
        )
        lbl.pack(anchor="w", pady=(2, 0))
        return lbl

    def _parsuj_float(self, widget: ttk.Entry, nazov_pola: str) -> float | None:
        text = widget.get().strip().replace(",", ".")
        try:
            return float(text)
        except ValueError:
            messagebox.showwarning(
                "Neplatný vstup",
                f"Pole „{nazov_pola}“ musí obsahovať platné číslo.",
            )
            return None

    def _nacitaj_rozsah_a_pocet(self) -> tuple[int, float, float] | None:
        try:
            pocet = int(self.vstup_pocet.get().strip())
        except ValueError:
            messagebox.showwarning(
                "Neplatný počet",
                "Počet hodnôt musí byť celé číslo (minimálne 50).",
            )
            return None

        if pocet < 50:
            messagebox.showinfo(
                "Minimálny počet hodnôt",
                "Podľa zadania musí mať pole aspoň 50 hodnôt. Nastavujem počet na 50.",
            )
            pocet = 50
            self.vstup_pocet.delete(0, tk.END)
            self.vstup_pocet.insert(0, "50")

        od_hod = self._parsuj_float(self.vstup_od, "Od")
        do_hod = self._parsuj_float(self.vstup_do, "Do")
        if od_hod is None or do_hod is None:
            return None

        if od_hod >= do_hod:
            messagebox.showwarning(
                "Neplatný rozsah",
                "Hodnota „Od“ musí byť menšia ako hodnota „Do“.",
            )
            return None

        return pocet, od_hod, do_hod

    def generuj_nove_hodnoty(self) -> None:
        parametre = self._nacitaj_rozsah_a_pocet()
        if parametre is None:
            return

        pocet, od_hod, do_hod = parametre
        self.povodne_hodnoty = [
            round(random.uniform(od_hod, do_hod), 2) for _ in range(pocet)
        ]
        self.prepocitaj_vsetko()

    def prepocitaj_vsetko(self) -> None:
        x_hodnota = self._parsuj_float(self.vstup_x, "Číslo x")
        if x_hodnota is None or not self.povodne_hodnoty:
            return

        zostupne = self.smer_zoradenia.get() == "zostupne"
        min_hodnota = min(self.povodne_hodnoty)
        max_hodnota = max(self.povodne_hodnoty)
        priemer = sum(self.povodne_hodnoty) / len(self.povodne_hodnoty)
        self.zoradene_hodnoty = sorted(self.povodne_hodnoty, reverse=zostupne)
        self.vypocitane_hodnoty = [vzorec(h, x_hodnota) for h in self.povodne_hodnoty]
        priamy_vysledok_x = vzorec(x_hodnota, x_hodnota)

        self.statistiky = {
            "x": x_hodnota,
            "priamy_vysledok_x": priamy_vysledok_x,
            "pocet": len(self.povodne_hodnoty),
            "min_povodne": min_hodnota,
            "max_povodne": max_hodnota,
            "priemer_povodne": round(priemer, 2),
            "min_vypocitane": min(self.vypocitane_hodnoty),
            "max_vypocitane": max(self.vypocitane_hodnoty),
            "zoradenie": "zostupne" if zostupne else "vzostupne",
        }

        self.lbl_pocet_val.config(text=str(len(self.povodne_hodnoty)))
        self.lbl_min_val.config(text=f"{min_hodnota:.2f}")
        self.lbl_max_val.config(text=f"{max_hodnota:.2f}")
        self.lbl_priemer_val.config(text=f"{priemer:.2f}")
        self.lbl_x_val.config(text=f"y = {priamy_vysledok_x:.2f}")

        self._aktualizuj_tabulku()
        self._aktualizuj_graf(x_hodnota, min_hodnota, max_hodnota)

    def _aktualizuj_tabulku(self) -> None:
        for riadok in self.tabulka.get_children():
            self.tabulka.delete(riadok)

        for poradie, (pov_h, vyp_h, zor_h) in enumerate(
            zip(self.povodne_hodnoty, self.vypocitane_hodnoty, self.zoradene_hodnoty),
            start=1,
        ):
            tag = "parny" if poradie % 2 == 0 else "neparny"
            self.tabulka.insert(
                "",
                tk.END,
                values=(poradie, f"{pov_h:.2f}", f"{vyp_h:.2f}", f"{zor_h:.2f}"),
                tags=(tag,),
            )

    def _aktualizuj_graf(
        self, x_hodnota: float, min_hodnota: float, max_hodnota: float
    ) -> None:
        self.ax.clear()
        self.ax.set_facecolor(self.bg_card)
        indexy = list(range(1, len(self.povodne_hodnoty) + 1))

        self.ax.plot(
            indexy,
            self.povodne_hodnoty,
            label="Pôvodné hodnoty",
            color=self.accent,
            linewidth=2.0,
            alpha=0.92,
        )
        self.ax.fill_between(
            indexy,
            self.povodne_hodnoty,
            color=self.accent,
            alpha=0.07,
        )

        self.ax.plot(
            indexy,
            self.vypocitane_hodnoty,
            label=f"Vypočítané (y = {x_hodnota}·x_i + 10)",
            color=self.secondary_line,
            linewidth=2.0,
            linestyle="--",
            alpha=0.92,
        )

        if self.zobrazit_zoradene_var.get():
            smer = self.smer_zoradenia.get()
            self.ax.plot(
                indexy,
                self.zoradene_hodnoty,
                label=f"Zoradené ({smer})",
                color=self.sorted_line,
                linewidth=1.6,
                linestyle="-.",
                alpha=0.85,
            )

        min_idx = self.povodne_hodnoty.index(min_hodnota) + 1
        max_idx = self.povodne_hodnoty.index(max_hodnota) + 1

        self.ax.scatter([min_idx], [min_hodnota], color="#EF4444", s=45, zorder=5)
        self.ax.scatter([max_idx], [max_hodnota], color="#10B981", s=45, zorder=5)

        # Bezpečné posunutie popiskov, aby nepresahovali okraje grafu
        n = len(self.povodne_hodnoty)
        max_dx = -55 if max_idx > n * 0.82 else (55 if max_idx < n * 0.18 else 0)
        min_dx = -55 if min_idx > n * 0.82 else (55 if min_idx < n * 0.18 else 0)

        self.ax.annotate(
            f"Min {min_hodnota:.2f}",
            xy=(min_idx, min_hodnota),
            xytext=(min_dx, -16),
            textcoords="offset points",
            ha="center",
            fontsize=8,
            fontweight="bold",
            color="#B91C1C",
            bbox=dict(
                boxstyle="round,pad=0.2",
                facecolor="#FEF2F2",
                edgecolor="#FECACA",
                lw=0.8,
            ),
        )
        self.ax.annotate(
            f"Max {max_hodnota:.2f}",
            xy=(max_idx, max_hodnota),
            xytext=(max_dx, 12),
            textcoords="offset points",
            ha="center",
            fontsize=8,
            fontweight="bold",
            color="#047857",
            bbox=dict(
                boxstyle="round,pad=0.2",
                facecolor="#ECFDF5",
                edgecolor="#A7F3D0",
                lw=0.8,
            ),
        )

        self.ax.set_xlabel("Poradové číslo", color=self.fg_muted, fontsize=9)
        self.ax.set_ylabel("Hodnota", color=self.fg_muted, fontsize=9)
        self.ax.tick_params(colors=self.fg_muted, labelsize=8.5)
        self.ax.spines["top"].set_visible(False)
        self.ax.spines["right"].set_visible(False)
        self.ax.spines["left"].set_color(self.border_soft)
        self.ax.spines["bottom"].set_color(self.border_soft)
        self.ax.grid(True, linestyle="-", color=self.bg_subtle, linewidth=1.0)
        self.ax.legend(
            fontsize=8.5,
            frameon=True,
            facecolor=self.bg_card,
            edgecolor=self.border_soft,
            loc="upper left",
        )
        self.fig.tight_layout(pad=1.2)
        self.canvas.draw()

    def exportuj_do_excelu(self) -> None:
        if openpyxl is None:
            messagebox.showerror(
                "Chýba knižnica openpyxl",
                "Pre export do Excelu (.xlsx) nainštalujte knižnicu príkazom:\npip install openpyxl",
            )
            return

        if not self.povodne_hodnoty:
            messagebox.showwarning(
                "Žiadne dáta", "Nie sú k dispozícii žiadne hodnoty na export."
            )
            return

        cesta = filedialog.asksaveasfilename(
            title="Uložiť výsledky do Excelu",
            defaultextension=".xlsx",
            initialdir=os.getcwd(),
            initialfile="vysledky_zadanie2.xlsx",
            filetypes=[("Excel súbor (*.xlsx)", "*.xlsx")],
        )
        if not cesta:
            return

        try:
            wb = openpyxl.Workbook()
            ws_data = wb.active
            ws_data.title = "Hodnoty"

            ws_data.append(["Poradie", "Pôvodná", "Vypočítaná (y)", "Zoradená"])
            for poradie, (pov_h, vyp_h, zor_h) in enumerate(
                zip(self.povodne_hodnoty, self.vypocitane_hodnoty, self.zoradene_hodnoty),
                start=1,
            ):
                ws_data.append([poradie, pov_h, vyp_h, zor_h])

            ws_stat = wb.create_sheet(title="Štatistika")
            ws_stat.append(["Parameter", "Hodnota"])
            for kluc, hodnota in self.statistiky.items():
                ws_stat.append([kluc, hodnota])

            wb.save(cesta)
            messagebox.showinfo("Export úspešný", f"Súbor bol uložený:\n{cesta}")
        except OSError as err:
            messagebox.showerror(
                "Chyba pri ukladaní", f"Nepodarilo sa uložiť súbor:\n{err}"
            )


if __name__ == "__main__":
    root = tk.Tk()
    app = Aplikacia(root)
    root.mainloop()