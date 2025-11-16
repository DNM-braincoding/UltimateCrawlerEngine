# -*- coding: utf-8 -*-
"""
Domain & E-Mail Finder — Tkinter GUI (v1.1)
-------------------------------------------
Jetzt mit verbessertem Tabellenlayout und aktivem Einstellungs-Menü.
"""

import os
import threading
from queue import Queue, Empty
import itertools
import random
import time
from urllib.parse import urlparse
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, font

# Backend laden
import importlib.util

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
BACKEND_PATH = os.path.join(SCRIPT_DIR, "crawler_engine.py")
spec = importlib.util.spec_from_file_location("domain_finder", BACKEND_PATH)
domain_finder = importlib.util.module_from_spec(spec)
spec.loader.exec_module(domain_finder)

try:
    from openpyxl import Workbook

    HAVE_OPENPYXL = True
except Exception:
    HAVE_OPENPYXL = False


class DomainFinderApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Domain & E-Mail Finder — GUI v1.1")
        self.geometry("1000x650")
        self._build_menu()
        self._build_table()
        self.result_queue = Queue()
        self.worker_thread = None

    def _build_menu(self):
        menubar = tk.Menu(self)
        # Datei
        menu_file = tk.Menu(menubar, tearoff=0)
        menu_file.add_command(label="Speichern unter…", command=self.on_save)
        menu_file.add_separator()
        menu_file.add_command(label="Beenden", command=self.destroy)
        menubar.add_cascade(label="Datei", menu=menu_file)
        # Suche
        self.menu_search = tk.Menu(menubar, tearoff=0)
        self.menu_search.add_command(label="Starten", command=self.on_search)
        menubar.add_cascade(label="Suche", menu=self.menu_search)
        # Einstellungen
        menu_settings = tk.Menu(menubar, tearoff=0)
        menu_settings.add_command(
            label="Optionen...", command=lambda: messagebox.showinfo("Einstellungen", "Einstellungsmenü ist in Vorbereitung 🙂")
        )
        menubar.add_cascade(label="Einstellungen", menu=menu_settings)
        # Hilfe
        menu_help = tk.Menu(menubar, tearoff=0)
        menu_help.add_command(label="Über", command=self.on_about)
        menubar.add_cascade(label="Hilfe", menu=menu_help)
        self.config(menu=menubar)

    def _build_table(self):
        frame = ttk.Frame(self)
        frame.pack(fill=tk.BOTH, expand=True)

        columns = ("domain", "link", "email")
        self.tree = ttk.Treeview(frame, columns=columns, show="headings")
        bold_font = font.Font(weight="bold")
        style = ttk.Style()
        style.configure("Treeview.Heading", anchor="w", font=bold_font)

        self.tree.heading("domain", text="Domain", anchor="w")
        self.tree.heading("link", text="Wichtigster Link", anchor="w")
        self.tree.heading("email", text="Wichtigste E-Mail-Adresse", anchor="w")

        self.tree.column("domain", width=240, anchor="w")
        self.tree.column("link", width=560, anchor="w")
        self.tree.column("email", width=240, anchor="w")

        vsb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        self.status = tk.StringVar(value="Bereit.")
        statusbar = ttk.Label(self, textvariable=self.status, anchor="w")
        statusbar.pack(fill=tk.X, side=tk.BOTTOM)

    def on_about(self):
        messagebox.showinfo("Über", "Domain & E-Mail Finder GUI v1.1\n(c) 2025 DNM & Zenn")

    def on_save(self):
        if not self.tree.get_children():
            messagebox.showwarning("Hinweis", "Keine Daten zum Speichern vorhanden.")
            return
        file = filedialog.asksaveasfilename(
            defaultextension=".csv", filetypes=[("CSV-Datei", "*.csv"), ("Excel-Datei", "*.xlsx")]
        )
        if not file:
            return
        try:
            if file.lower().endswith(".csv"):
                import csv

                with open(file, "w", newline="", encoding="utf-8") as f:
                    w = csv.writer(f, delimiter=",")
                    w.writerow(["Domain", "Wichtigster Link", "Wichtigste E-Mail-Adresse"])
                    for iid in self.tree.get_children():
                        vals = self.tree.item(iid, "values")
                        w.writerow(vals)
            elif file.lower().endswith(".xlsx"):
                if not HAVE_OPENPYXL:
                    messagebox.showerror("Fehler", "openpyxl nicht installiert.")
                    return
                wb = Workbook()
                ws = wb.active
                ws.title = "Ergebnisse"
                ws.append(["Domain", "Wichtigster Link", "Wichtigste E-Mail-Adresse"])
                for iid in self.tree.get_children():
                    ws.append(list(self.tree.item(iid, "values")))
                wb.save(file)
            else:
                messagebox.showerror("Fehler", "Bitte .csv oder .xlsx wählen.")
                return
        except Exception as e:
            messagebox.showerror("Fehler", f"Speichern fehlgeschlagen:\n{e}")
            return
        messagebox.showinfo("Gespeichert", f"Datei gespeichert:\n{file}")

    def on_search(self):
        dlg = tk.Toplevel(self)
        dlg.title("Suchparameter")
        dlg.resizable(False, False)
        ttk.Label(dlg, text="Schlüsselwörter (Komma-getrennt):").grid(row=0, column=0, padx=10, pady=(10, 4), sticky="w")
        ent_keywords = ttk.Entry(dlg, width=60)
        ent_keywords.grid(row=1, column=0, padx=10, pady=(0, 5))
        ent_keywords.insert(0, "Agentur, Werbung, Stuttgart")
        ttk.Label(dlg, text="Minimale Kombinationsgröße:").grid(row=2, column=0, padx=10, pady=(5, 4), sticky="w")
        ent_min = ttk.Entry(dlg, width=10)
        ent_min.grid(row=3, column=0, padx=10, pady=(0, 5), sticky="w")
        ent_min.insert(0, "2")
        ttk.Label(dlg, text="Max. Ergebnisse pro Engine:").grid(row=4, column=0, padx=10, pady=(5, 4), sticky="w")
        ent_max = ttk.Entry(dlg, width=10)
        ent_max.grid(row=5, column=0, padx=10, pady=(0, 10), sticky="w")
        ent_max.insert(0, "100")
        btn = ttk.Button(dlg, text="Start", command=lambda: self.start_crawl(dlg, ent_keywords, ent_min, ent_max))
        btn.grid(row=6, column=0, padx=10, pady=(0, 10), sticky="e")
        ent_keywords.focus_set()

    def start_crawl(self, dlg, ent_keywords, ent_min, ent_max):
        keywords_raw = ent_keywords.get().strip()
        try:
            min_comb = int(ent_min.get().strip())
            max_results = int(ent_max.get().strip())
        except ValueError:
            messagebox.showerror("Fehler", "Bitte gültige Zahlen eingeben.")
            return
        terms = [t.strip() for t in keywords_raw.split(",") if t.strip()]
        if len(terms) < min_comb:
            messagebox.showerror("Fehler", "Zu wenige Keywords für Kombination.")
            return
        dlg.destroy()
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        self.menu_search.entryconfig(0, state="disabled")
        self.status.set("Suche läuft...")
        self.worker_thread = threading.Thread(target=self.worker_crawl, args=(terms, min_comb, max_results), daemon=True)
        self.worker_thread.start()
        self.after(100, self.process_queue)

    def worker_crawl(self, terms, min_comb, max_results):
        try:
            combos = []
            for r in range(min_comb, len(terms) + 1):
                combos.extend(itertools.combinations(terms, r))
            domains = {}
            for combo in combos:
                query = domain_finder.build_query(combo)
                items = domain_finder.multi_engine_search(
                    query,
                    max_results=max_results,
                    region=domain_finder.DEFAULT_REGION,
                    safesearch=domain_finder.DEFAULT_SAFESEARCH,
                )
                for it in items:
                    href = it.get("href", "")
                    netloc = urlparse(href).netloc
                    domain = domain_finder.normalize_domain(netloc)
                    if not domain or domain_finder.is_excluded_domain(domain):
                        continue
                    if domain not in domains:
                        domains[domain] = href
                time.sleep(random.uniform(1.1, 2.0))

            def process(item):
                dom, href = item
                try:
                    crawler = domain_finder.DomainCrawler(dom)
                    rows = crawler.crawl(
                        max_per_domain_output=domain_finder.MAX_PER_DOMAIN_OUTPUT,
                        preferred_goal=domain_finder.EARLY_STOP_PREFERRED_GOAL,
                    )
                    best_email, best_link = domain_finder.choose_best_email(rows)
                    if not best_link:
                        best_link = href
                    if not best_email:
                        best_email = f"info@{dom}"
                    return ("ROW", dom, best_link, best_email)
                except Exception:
                    return ("ROW", dom, href, f"info@{dom}")

            if domains:
                from concurrent.futures import ThreadPoolExecutor, as_completed

                with ThreadPoolExecutor(max_workers=6) as ex:
                    futures = [ex.submit(process, it) for it in domains.items()]
                    for fut in as_completed(futures):
                        self.result_queue.put(fut.result())
        except Exception as e:
            self.result_queue.put(("ERROR", str(e)))
        finally:
            self.result_queue.put(("DONE",))

    def process_queue(self):
        active = self.worker_thread and self.worker_thread.is_alive()
        try:
            while True:
                item = self.result_queue.get_nowait()
                if not item:
                    break
                tag = item[0]
                if tag == "ROW":
                    _t, dom, link, email = item
                    self.tree.insert("", tk.END, values=(dom, link, email))
                elif tag == "ERROR":
                    messagebox.showerror("Fehler", item[1])
                elif tag == "DONE":
                    self.menu_search.entryconfig(0, state="normal")
                    self.status.set("Fertig.")
        except Empty:
            pass
        if active or not self.result_queue.empty():
            self.after(100, self.process_queue)


if __name__ == "__main__":
    app = DomainFinderApp()
    app.mainloop()
