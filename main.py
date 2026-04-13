import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import threading
import os
import math
# ── Matplotlib inside Tkinter ─────────────────────────────────────────────
import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import numpy as np

from data_loader import (load_raw, monthly_summary, product_summary,
                         region_summary, rep_summary, channel_summary,
                         kpi_summary, filter_df)
from exporter import export_report

# ── Palette ────────────────────────────────────────────────────────────────
BG       = "#0A0A0F"
SURFACE  = "#1A1A26"
SURFACE2 = "#22223A"
CARD     = "#2A2A42"
GOLD     = "#F5C842"
GOLD2    = "#FFE082"
TEXT     = "#F0EEF8"
TEXT2    = "#B0AEC8"
MUTED    = "#6B6988"
BORDER   = "#2E2E48"
GREEN    = "#22C55E"
RED      = "#EF4444"
TEAL     = "#2DD4BF"
PURPLE   = "#A78BFA"
ORANGE   = "#F97316"
PINK     = "#EC4899"
INDIGO   = "#6366F1"

CHART_COLORS = [INDIGO, GREEN, GOLD, TEAL, PURPLE, ORANGE, PINK, RED]
CHART_BG     = "#12121A"
CHART_TEXT   = "#B0AEC8"

plt.rcParams.update({
    "figure.facecolor":  CHART_BG,
    "axes.facecolor":    CHART_BG,
    "axes.edgecolor":    BORDER,
    "axes.labelcolor":   CHART_TEXT,
    "text.color":        CHART_TEXT,
    "xtick.color":       CHART_TEXT,
    "ytick.color":       CHART_TEXT,
    "grid.color":        BORDER,
    "grid.linewidth":    0.5,
    "axes.titlecolor":   GOLD,
    "axes.titlesize":    11,
    "axes.titleweight":  "bold",
    "font.family":       "sans-serif",
})

class SalesApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Sales Data Analysis — FY 2024")
        self.root.geometry("1300x820")
        self.root.minsize(1100, 700)
        self.root.configure(bg=BG)

        self.df_raw = None
        self.df_filtered = None
        self.status_var = tk.StringVar(value="⏳  Loading data...")

        # Filter vars
        self.f_month   = tk.StringVar(value="All")
        self.f_region  = tk.StringVar(value="All")
        self.f_product = tk.StringVar(value="All")
        self.f_channel = tk.StringVar(value="All")
        self.f_rep     = tk.StringVar(value="All")

        self._build_ui()
        self._load_async()

    # ── UI BUILD ───────────────────────────────────────────────────────────
    def _build_ui(self):
        self._build_topbar()
        tk.Frame(self.root, bg=BORDER, height=1).pack(fill="x")
        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True)
        self._build_sidebar(body)
        tk.Frame(body, bg=BORDER, width=1).pack(side="left", fill="y")
        self._build_main(body)

    def _build_topbar(self):
        bar = tk.Frame(self.root, bg=SURFACE, height=58)
        bar.pack(fill="x"); bar.pack_propagate(False)
        tk.Label(bar, text="📊", font=("Helvetica", 24),
                 bg=SURFACE, fg=GOLD).pack(side="left", padx=(16,4))
        tk.Label(bar, text="Sales Data Analysis",
                 font=("Georgia", 18, "bold"), bg=SURFACE, fg=GOLD).pack(side="left")
        tk.Label(bar, text="  ·  FY 2024  ·  480 Transactions  ·  10 Products  ·  5 Regions",
                 font=("Helvetica", 9), bg=SURFACE, fg=MUTED).pack(side="left")

        # Export button
        tk.Button(bar, text="⬇  Export Excel",
                  bg=GREEN, fg=BG, font=("Helvetica", 10, "bold"),
                  relief="flat", bd=0, padx=16, pady=8,
                  activebackground="#16A34A", cursor="hand2",
                  command=self._export_excel).pack(side="right", padx=16, pady=10)

        tk.Label(bar, textvariable=self.status_var, font=("Helvetica", 8),
                 bg=SURFACE, fg=MUTED).pack(side="right", padx=8)

    def _build_sidebar(self, parent):
        sb = tk.Frame(parent, bg=SURFACE, width=210)
        sb.pack(side="left", fill="y"); sb.pack_propagate(False)

        tk.Label(sb, text="FILTERS", font=("Helvetica", 8, "bold"),
                 bg=SURFACE, fg=MUTED).pack(anchor="w", padx=14, pady=(16,8))

        self._filter_dd(sb, "Month",    self.f_month,   [])
        self._filter_dd(sb, "Region",   self.f_region,  [])
        self._filter_dd(sb, "Product",  self.f_product, [])
        self._filter_dd(sb, "Channel",  self.f_channel, [])
        self._filter_dd(sb, "Sales Rep",self.f_rep,     [])

        tk.Frame(sb, bg=BORDER, height=1).pack(fill="x", padx=14, pady=12)

        tk.Button(sb, text="Apply Filters",
                  bg=GOLD, fg=BG, font=("Helvetica", 10, "bold"),
                  relief="flat", bd=0, padx=10, pady=8,
                  activebackground=GOLD2, cursor="hand2",
                  command=self._apply_filters).pack(fill="x", padx=14)

        tk.Button(sb, text="Reset All",
                  bg=SURFACE2, fg=TEXT2, font=("Helvetica", 9),
                  relief="flat", bd=0, padx=10, pady=7,
                  activebackground=CARD, cursor="hand2",
                  command=self._reset_filters).pack(fill="x", padx=14, pady=(6,0))

    def _filter_dd(self, parent, label, var, opts):
        tk.Label(parent, text=label.upper(), font=("Helvetica", 7, "bold"),
                 bg=SURFACE, fg=MUTED).pack(anchor="w", padx=14, pady=(8,2))
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Dark.TCombobox",
                        fieldbackground=CARD, background=CARD,
                        foreground=TEXT, arrowcolor=GOLD,
                        selectbackground=CARD, selectforeground=GOLD,
                        bordercolor=BORDER, darkcolor=CARD, lightcolor=CARD)
        cb = ttk.Combobox(parent, textvariable=var, values=["All"] + opts,
                          style="Dark.TCombobox", state="readonly",
                          font=("Helvetica", 9))
        cb.pack(fill="x", padx=14)
        setattr(self, f"_cb_{label.replace(' ','_')}", cb)

    def _build_main(self, parent):
        self.main = tk.Frame(parent, bg=BG)
        self.main.pack(fill="both", expand=True)

        # Tab bar
        self.tab_var = tk.StringVar(value="Dashboard")
        tab_bar = tk.Frame(self.main, bg=SURFACE, height=42)
        tab_bar.pack(fill="x"); tab_bar.pack_propagate(False)
        self._tab_btns = {}
        for tab in ["Dashboard", "Monthly", "Products", "Regions", "Sales Reps", "Raw Data"]:
            btn = tk.Button(tab_bar, text=tab,
                            font=("Helvetica", 10),
                            bg=SURFACE, fg=TEXT2,
                            relief="flat", bd=0, padx=18,
                            activebackground=SURFACE2,
                            cursor="hand2",
                            command=lambda t=tab: self._switch_tab(t))
            btn.pack(side="left", fill="y")
            self._tab_btns[tab] = btn

        tk.Frame(self.main, bg=BORDER, height=1).pack(fill="x")

        # Content area
        self.content = tk.Frame(self.main, bg=BG)
        self.content.pack(fill="both", expand=True)

    # ── TAB SWITCHING ──────────────────────────────────────────────────────
    def _switch_tab(self, tab):
        self.tab_var.set(tab)
        for t, btn in self._tab_btns.items():
            if t == tab:
                btn.config(bg=CARD, fg=GOLD, font=("Helvetica", 10, "bold"))
            else:
                btn.config(bg=SURFACE, fg=TEXT2, font=("Helvetica", 10))
        for w in self.content.winfo_children():
            w.destroy()
        if self.df_filtered is None:
            return
        if   tab == "Dashboard":  self._tab_dashboard()
        elif tab == "Monthly":    self._tab_monthly()
        elif tab == "Products":   self._tab_products()
        elif tab == "Regions":    self._tab_regions()
        elif tab == "Sales Reps": self._tab_reps()
        elif tab == "Raw Data":   self._tab_raw()

    # ── DASHBOARD TAB ──────────────────────────────────────────────────────
    def _tab_dashboard(self):
        kpi = kpi_summary(self.df_filtered)
        mo  = monthly_summary(self.df_filtered)
        pr  = product_summary(self.df_filtered)

        # Scroll canvas
        canvas, frame = self._scrollable(self.content)

        # KPI cards
        kpi_frame = tk.Frame(frame, bg=BG)
        kpi_frame.pack(fill="x", padx=16, pady=(16,8))

        cards = [
            ("💰 Total Revenue",  f"₹{kpi['total_revenue']:,.0f}", GOLD),
            ("📈 Gross Profit",   f"₹{kpi['total_profit']:,.0f}",  GREEN),
            ("🎯 Net Margin",     f"{kpi['avg_margin']:.1f}%",      TEAL),
            ("📋 Total Orders",   f"{kpi['total_orders']:,}",       PURPLE),
            ("📦 Units Sold",     f"{kpi['total_units']:,}",        PINK),
            ("💵 Avg Order",      f"₹{kpi['avg_order']:,.0f}",      ORANGE),
        ]
        for i, (label, val, color) in enumerate(cards):
            card = tk.Frame(kpi_frame, bg=CARD, padx=14, pady=12)
            card.grid(row=0, column=i, padx=6, sticky="nsew")
            kpi_frame.columnconfigure(i, weight=1)
            tk.Label(card, text=label, font=("Helvetica", 8, "bold"),
                     bg=CARD, fg=MUTED).pack(anchor="w")
            tk.Label(card, text=val, font=("Georgia", 15, "bold"),
                     bg=CARD, fg=color).pack(anchor="w", pady=(4,0))

        # Best badges
        badge_row = tk.Frame(frame, bg=BG)
        badge_row.pack(fill="x", padx=16, pady=(0,12))
        badges = [
            ("🏆 Best Month",   kpi["best_month"]),
            ("⭐ Best Product", kpi["best_product"]),
            ("🌍 Best Region",  kpi["best_region"]),
            ("👑 Top Rep",      kpi["best_rep"]),
        ]
        for i, (label, val) in enumerate(badges):
            b = tk.Frame(badge_row, bg=SURFACE2, padx=12, pady=8)
            b.grid(row=0, column=i, padx=6, sticky="nsew")
            badge_row.columnconfigure(i, weight=1)
            tk.Label(b, text=label, font=("Helvetica", 8),
                     bg=SURFACE2, fg=MUTED).pack(anchor="w")
            tk.Label(b, text=val, font=("Helvetica", 11, "bold"),
                     bg=SURFACE2, fg=TEXT, wraplength=180).pack(anchor="w", pady=(2,0))

        # Charts row
        chart_frame = tk.Frame(frame, bg=BG)
        chart_frame.pack(fill="x", padx=16, pady=(0,16))
        chart_frame.columnconfigure(0, weight=3)
        chart_frame.columnconfigure(1, weight=2)

        # Left: Revenue + Profit bar
        fig1 = Figure(figsize=(7, 3.4), facecolor=CHART_BG)
        ax1  = fig1.add_subplot(111)
        x    = np.arange(len(mo))
        w    = 0.38
        ax1.bar(x - w/2, mo["Revenue"]/1e6, width=w, color=INDIGO,
                label="Revenue (₹M)", alpha=0.9)
        ax1.bar(x + w/2, mo["Profit"]/1e6,  width=w, color=GREEN,
                label="Profit (₹M)",  alpha=0.9)
        ax1.set_xticks(x); ax1.set_xticklabels(mo["Month"], rotation=45, fontsize=8)
        ax1.set_title("Monthly Revenue vs Profit (₹ Millions)")
        ax1.legend(fontsize=8, facecolor=CHART_BG, edgecolor=BORDER, labelcolor=CHART_TEXT)
        ax1.grid(axis="y", alpha=0.3)
        fig1.tight_layout(pad=1.5)
        self._embed_chart(chart_frame, fig1, row=0, col=0)

        # Right: Product revenue pie
        fig2 = Figure(figsize=(4.5, 3.4), facecolor=CHART_BG)
        ax2  = fig2.add_subplot(111)
        top_pr = pr.head(6)
        wedges, texts, autotexts = ax2.pie(
            top_pr["Revenue"], labels=None,
            colors=CHART_COLORS[:len(top_pr)],
            autopct="%1.1f%%", pctdistance=0.8,
            startangle=140, wedgeprops=dict(linewidth=0.5, edgecolor=CHART_BG))
        for at in autotexts:
            at.set_fontsize(7); at.set_color(TEXT)
        ax2.set_title("Revenue by Product (Top 6)")
        ax2.legend(top_pr["Product"].str[:14], fontsize=7,
                   loc="lower center", ncol=2,
                   facecolor=CHART_BG, edgecolor=BORDER, labelcolor=CHART_TEXT,
                   bbox_to_anchor=(0.5, -0.22))
        fig2.tight_layout(pad=1.5)
        self._embed_chart(chart_frame, fig2, row=0, col=1)

        # Margin trend line
        fig3 = Figure(figsize=(12, 2.8), facecolor=CHART_BG)
        ax3  = fig3.add_subplot(111)
        ax3.plot(mo["Month"], mo["Margin %"], color=GOLD, linewidth=2.5,
                 marker="o", markersize=5, markerfacecolor=GOLD)
        ax3.fill_between(range(len(mo)), mo["Margin %"].values,
                         alpha=0.15, color=GOLD)
        ax3.set_title("Profit Margin Trend (%)")
        ax3.set_xticks(range(len(mo)))
        ax3.set_xticklabels(mo["Month"], rotation=0, fontsize=8)
        ax3.grid(alpha=0.3)
        fig3.tight_layout(pad=1.5)
        chart3_frame = tk.Frame(frame, bg=BG)
        chart3_frame.pack(fill="x", padx=16, pady=(0,20))
        self._embed_chart(chart3_frame, fig3, row=0, col=0, sticky="ew")
        chart3_frame.columnconfigure(0, weight=1)

    # ── MONTHLY TAB ────────────────────────────────────────────────────────
    def _tab_monthly(self):
        mo = monthly_summary(self.df_filtered)
        canvas, frame = self._scrollable(self.content)

        # Table
        cols = ["Month","Orders","Qty","Revenue (₹)","Cost (₹)",
                "Profit (₹)","Margin %","Avg Order","MoM Growth %"]
        tree = self._make_tree(frame, cols,
                               [80,70,70,130,120,120,90,120,110])
        for _, row in mo.iterrows():
            mom = f"{row['MoM Growth %']:+.1f}%" if not math.isnan(row.get('MoM Growth %', float('nan'))) else "—"
            tree.insert("", "end", values=(
                row["Month"], int(row["Orders"]), int(row["Quantity"]),
                f"₹{row['Revenue']:,.0f}", f"₹{row['Cost']:,.0f}",
                f"₹{row['Profit']:,.0f}", f"{row['Margin %']:.1f}%",
                f"₹{row['Avg Order']:,.0f}", mom
            ))
        tree.pack(fill="x", padx=16, pady=(12,8))

        # Chart
        fig = Figure(figsize=(13, 3.8), facecolor=CHART_BG)
        ax  = fig.add_subplot(111)
        x   = np.arange(len(mo))
        w   = 0.28
        ax.bar(x - w, mo["Revenue"]/1e6,  width=w, color=INDIGO, label="Revenue")
        ax.bar(x,     mo["Cost"]/1e6,     width=w, color=ORANGE, label="Cost")
        ax.bar(x + w, mo["Profit"]/1e6,   width=w, color=GREEN,  label="Profit")
        ax.set_xticks(x); ax.set_xticklabels(mo["Month"])
        ax.set_title("Monthly Revenue / Cost / Profit (₹ Millions)")
        ax.legend(fontsize=9, facecolor=CHART_BG, edgecolor=BORDER, labelcolor=CHART_TEXT)
        ax.grid(axis="y", alpha=0.3)
        fig.tight_layout(pad=1.5)
        cf = tk.Frame(frame, bg=BG)
        cf.pack(fill="x", padx=16, pady=(0,20))
        cf.columnconfigure(0, weight=1)
        self._embed_chart(cf, fig, 0, 0, sticky="ew")

    # ── PRODUCTS TAB ───────────────────────────────────────────────────────
    def _tab_products(self):
        pr = product_summary(self.df_filtered)
        canvas, frame = self._scrollable(self.content)

        cols = ["Product","Units","Revenue (₹)","Cost (₹)","Profit (₹)",
                "Margin %","Rev Share %","Orders"]
        tree = self._make_tree(frame, cols,
                               [190,80,130,120,120,90,100,80])
        for _, row in pr.iterrows():
            tree.insert("", "end", values=(
                row["Product"], int(row["Units"]),
                f"₹{row['Revenue']:,.0f}", f"₹{row['Cost']:,.0f}",
                f"₹{row['Profit']:,.0f}", f"{row['Margin %']:.1f}%",
                f"{row['Revenue Share %']:.1f}%", int(row["Orders"])
            ))
        tree.pack(fill="x", padx=16, pady=(12,8))

        cf = tk.Frame(frame, bg=BG)
        cf.pack(fill="x", padx=16, pady=(0,20))
        cf.columnconfigure(0, weight=2); cf.columnconfigure(1, weight=1)

        fig1 = Figure(figsize=(8, 3.6), facecolor=CHART_BG)
        ax1  = fig1.add_subplot(111)
        short = [p[:14] for p in pr["Product"]]
        bars  = ax1.barh(short[::-1], pr["Revenue"].values[::-1]/1e6,
                         color=CHART_COLORS[:len(pr)], alpha=0.9)
        ax1.set_title("Revenue by Product (₹ Millions)")
        ax1.grid(axis="x", alpha=0.3)
        fig1.tight_layout(pad=1.5)
        self._embed_chart(cf, fig1, 0, 0)

        fig2 = Figure(figsize=(5, 3.6), facecolor=CHART_BG)
        ax2  = fig2.add_subplot(111)
        top6 = pr.head(6)
        ax2.pie(top6["Revenue"], colors=CHART_COLORS[:6],
                autopct="%1.1f%%", pctdistance=0.75,
                startangle=140, wedgeprops=dict(linewidth=0.5, edgecolor=CHART_BG))
        ax2.legend(top6["Product"].str[:12], fontsize=7,
                   loc="lower center", ncol=2,
                   facecolor=CHART_BG, edgecolor=BORDER, labelcolor=CHART_TEXT,
                   bbox_to_anchor=(0.5, -0.28))
        ax2.set_title("Top 6 Products — Share")
        fig2.tight_layout(pad=1.5)
        self._embed_chart(cf, fig2, 0, 1)

    # ── REGIONS TAB ────────────────────────────────────────────────────────
    def _tab_regions(self):
        rg = region_summary(self.df_filtered)
        ch = channel_summary(self.df_filtered)
        canvas, frame = self._scrollable(self.content)

        cols = ["Region","Orders","Units","Revenue (₹)","Profit (₹)","Margin %"]
        tree = self._make_tree(frame, cols, [110,80,90,140,130,100])
        for _, row in rg.iterrows():
            tree.insert("", "end", values=(
                row["Region"], int(row["Orders"]), int(row["Units"]),
                f"₹{row['Revenue']:,.0f}", f"₹{row['Profit']:,.0f}",
                f"{row['Margin %']:.1f}%"
            ))
        tree.pack(fill="x", padx=16, pady=(12,8))

        cf = tk.Frame(frame, bg=BG)
        cf.pack(fill="x", padx=16, pady=(0,20))
        cf.columnconfigure(0, weight=1); cf.columnconfigure(1, weight=1)

        fig1 = Figure(figsize=(6.5, 3.4), facecolor=CHART_BG)
        ax1  = fig1.add_subplot(111)
        ax1.barh(rg["Region"][::-1], rg["Revenue"].values[::-1]/1e6,
                 color=CHART_COLORS[:len(rg)], alpha=0.9)
        ax1.set_title("Revenue by Region (₹ Millions)")
        ax1.grid(axis="x", alpha=0.3)
        fig1.tight_layout(pad=1.5)
        self._embed_chart(cf, fig1, 0, 0)

        fig2 = Figure(figsize=(5, 3.4), facecolor=CHART_BG)
        ax2  = fig2.add_subplot(111)
        ax2.pie(ch["Revenue"], labels=ch["Channel"],
                colors=CHART_COLORS[:len(ch)],
                autopct="%1.1f%%", startangle=90,
                wedgeprops=dict(linewidth=0.5, edgecolor=CHART_BG))
        ax2.set_title("Revenue by Channel")
        fig2.tight_layout(pad=1.5)
        self._embed_chart(cf, fig2, 0, 1)

    # ── SALES REPS TAB ─────────────────────────────────────────────────────
    def _tab_reps(self):
        sr = rep_summary(self.df_filtered)
        canvas, frame = self._scrollable(self.content)

        icons = ["🥇","🥈","🥉","4️⃣","5️⃣","6️⃣","7️⃣","8️⃣"]
        cols  = ["Rank","Sales Rep","Orders","Revenue (₹)","Profit (₹)","Margin %"]
        tree  = self._make_tree(frame, cols, [60,180,80,140,130,100])
        for i, (_, row) in enumerate(sr.iterrows()):
            tree.insert("", "end", values=(
                icons[i] if i < len(icons) else str(i+1),
                row["Sales Rep"], int(row["Orders"]),
                f"₹{row['Revenue']:,.0f}",
                f"₹{row['Profit']:,.0f}",
                f"{row['Margin %']:.1f}%"
            ))
        tree.pack(fill="x", padx=16, pady=(12,8))

        cf = tk.Frame(frame, bg=BG)
        cf.pack(fill="x", padx=16, pady=(0,20))
        cf.columnconfigure(0, weight=1)

        fig = Figure(figsize=(13, 3.6), facecolor=CHART_BG)
        ax  = fig.add_subplot(111)
        short = [n.split()[0] for n in sr["Sales Rep"]]
        x     = np.arange(len(sr))
        w     = 0.38
        ax.bar(x - w/2, sr["Revenue"].values/1e6, width=w,
               color=INDIGO, label="Revenue (₹M)", alpha=0.9)
        ax.bar(x + w/2, sr["Profit"].values/1e6,  width=w,
               color=GREEN,  label="Profit (₹M)",  alpha=0.9)
        ax.set_xticks(x); ax.set_xticklabels(short, rotation=30)
        ax.set_title("Sales Rep — Revenue vs Profit (₹ Millions)")
        ax.legend(fontsize=9, facecolor=CHART_BG, edgecolor=BORDER, labelcolor=CHART_TEXT)
        ax.grid(axis="y", alpha=0.3)
        fig.tight_layout(pad=1.5)
        self._embed_chart(cf, fig, 0, 0, sticky="ew")

    # ── RAW DATA TAB ───────────────────────────────────────────────────────
    def _tab_raw(self):
        frame = tk.Frame(self.content, bg=BG)
        frame.pack(fill="both", expand=True)

        info = tk.Label(frame,
                        text=f"Showing {len(self.df_filtered):,} of 480 transactions",
                        font=("Helvetica", 9), bg=BG, fg=MUTED)
        info.pack(anchor="w", padx=16, pady=(10,4))

        cols = list(self.df_filtered.columns)
        tree = ttk.Treeview(frame, columns=cols, show="headings",
                            selectmode="browse", height=28)
        widths = [70,60,160,80,130,100,80,120,80,120,110,110]
        for col, w in zip(cols, widths):
            tree.heading(col, text=col)
            tree.column(col, width=w, anchor="center")

        style = ttk.Style()
        style.configure("Treeview", background=SURFACE, foreground=TEXT,
                        fieldbackground=SURFACE, rowheight=24,
                        font=("Helvetica", 9))
        style.configure("Treeview.Heading", background=CARD, foreground=GOLD,
                        font=("Helvetica", 9, "bold"), relief="flat")
        style.map("Treeview", background=[("selected", CARD2 := "#32325A")],
                  foreground=[("selected", GOLD)])

        for _, row in self.df_filtered.iterrows():
            tree.insert("", "end", values=list(row))

        xsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        ysb = ttk.Scrollbar(frame, orient="vertical",   command=tree.yview)
        tree.configure(xscrollcommand=xsb.set, yscrollcommand=ysb.set)
        ysb.pack(side="right", fill="y", padx=(0,4))
        xsb.pack(side="bottom", fill="x", padx=16)
        tree.pack(fill="both", expand=True, padx=(16,0), pady=(0,4))

    # ── HELPERS ────────────────────────────────────────────────────────────
    def _scrollable(self, parent):
        outer = tk.Frame(parent, bg=BG)
        outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, bg=BG, highlightthickness=0)
        vsb    = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        frame  = tk.Frame(canvas, bg=BG)
        win    = canvas.create_window((0,0), window=frame, anchor="nw")
        frame.bind("<Configure>",
                   lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>",
                    lambda e: canvas.itemconfig(win, width=e.width))
        canvas.bind_all("<MouseWheel>",
                        lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        return canvas, frame

    def _make_tree(self, parent, cols, widths):
        style = ttk.Style()
        style.configure("Sales.Treeview",
                        background=SURFACE, foreground=TEXT,
                        fieldbackground=SURFACE, rowheight=26,
                        font=("Helvetica", 9))
        style.configure("Sales.Treeview.Heading",
                        background=CARD, foreground=GOLD,
                        font=("Helvetica", 9, "bold"), relief="flat")
        style.map("Sales.Treeview",
                  background=[("selected", "#32325A")],
                  foreground=[("selected", GOLD)])
        tree = ttk.Treeview(parent, columns=cols, show="headings",
                            selectmode="browse", style="Sales.Treeview",
                            height=14)
        for col, w in zip(cols, widths):
            tree.heading(col, text=col)
            tree.column(col, width=w, anchor="center")
        return tree

    def _embed_chart(self, parent, fig, row, col, sticky="nsew"):
        fc = FigureCanvasTkAgg(fig, master=parent)
        fc.draw()
        fc.get_tk_widget().grid(row=row, column=col, padx=4, pady=4, sticky=sticky)
        parent.rowconfigure(row, weight=1)

    # ── FILTERS ────────────────────────────────────────────────────────────
    def _apply_filters(self):
        if self.df_raw is None:
            return
        self.df_filtered = filter_df(
            self.df_raw,
            month   = self.f_month.get(),
            region  = self.f_region.get(),
            product = self.f_product.get(),
            channel = self.f_channel.get(),
            rep     = self.f_rep.get(),
        )
        n = len(self.df_filtered)
        self.status_var.set(f"✅  {n:,} transactions")
        self._switch_tab(self.tab_var.get())

    def _reset_filters(self):
        for v in [self.f_month, self.f_region, self.f_product,
                  self.f_channel, self.f_rep]:
            v.set("All")
        self._apply_filters()

    def _populate_dropdowns(self):
        months   = ["All"] + list(self.df_raw["Month"].unique())
        regions  = ["All"] + sorted(self.df_raw["Region"].unique())
        products = ["All"] + sorted(self.df_raw["Product"].unique())
        channels = ["All"] + sorted(self.df_raw["Channel"].unique())
        reps     = ["All"] + sorted(self.df_raw["Sales Rep"].unique())
        self._cb_Month["values"]     = months
        self._cb_Region["values"]    = regions
        self._cb_Product["values"]   = products
        self._cb_Channel["values"]   = channels
        self._cb_Sales_Rep["values"] = reps

    # ── EXPORT ─────────────────────────────────────────────────────────────
    def _export_excel(self):
        if self.df_filtered is None:
            messagebox.showinfo("Wait", "Data is still loading.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files","*.xlsx")],
            initialfile="Sales_Analysis_Export.xlsx",
            title="Save Excel Report")
        if not path:
            return
        try:
            mo = monthly_summary(self.df_filtered)
            pr = product_summary(self.df_filtered)
            rg = region_summary(self.df_filtered)
            sr = rep_summary(self.df_filtered)
            ch = channel_summary(self.df_filtered)
            kpi = kpi_summary(self.df_filtered)
            export_report(self.df_filtered, mo, pr, rg, sr, ch, kpi, path)
            messagebox.showinfo("✅ Exported!",
                                f"Excel report saved to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    # ── DATA LOADING ───────────────────────────────────────────────────────
    def _load_async(self):
        def _load():
            self.df_raw = load_raw()
            self.df_filtered = self.df_raw.copy()
            self.root.after(0, self._on_ready)
        threading.Thread(target=_load, daemon=True).start()

    def _on_ready(self):
        self.status_var.set(f"✅  {len(self.df_raw):,} transactions loaded")
        self._populate_dropdowns()
        self._switch_tab("Dashboard")
        # Highlight first tab
        self._tab_btns["Dashboard"].config(
            bg=CARD, fg=GOLD, font=("Helvetica", 10, "bold"))


# ── Entry point ────────────────────────────────────────────────────────────
if __name__ == "__main__":
    root = tk.Tk()
    app  = SalesApp(root)
    root.mainloop()
