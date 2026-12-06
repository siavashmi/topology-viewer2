# Topology Viewer for Jupyter: opens a separate window (tkinter) with 2 tabs
import os, re, io, base64, sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl
from PIL import Image, ImageTk

XLSX = "BUSHEHR-L3-Topology-siavash-2.xlsx"
VLAN_COL = 0

def classify(name):
    u = name.upper()
    if u.endswith("-VLAN"): return None
    if "OTN" in u: return "otn"
    if "ROUTER" in u: return "router"
    if re.search(r"\bMW\b", u): return "otn"
    return "service"

def to_chain(cells):
    items, pending, extra_links = [], [], []
    for x in cells:
        if not x: continue
        if str(x).startswith(">"):
            target = str(x)[2:].strip()
            if items:
                extra_links.append((len(items) - 1, target))
            continue
        if x.upper().endswith("-PORT"):
            pending.append(x[:-5])
        else:
            items.append((x, " / ".join(pending)))
            pending = []
    return items, extra_links

def clean_vlan(s):
    s = (s or "").strip()
    if s.upper().endswith("-VLAN"): 
        s = s[:-5].strip()
    try:
        f = float(s)
        if f == int(f): 
            s = str(int(f))
    except (ValueError, OverflowError):
        pass
    return s

def read_sheet(path):
    ws = openpyxl.load_workbook(path, data_only=True).active
    return [["" if c is None else str(c).strip() for c in r] for r in ws.iter_rows(values_only=True)]

class Viewer:
    CELL_W, CELL_H, PER_LINE = 200, 180, 5

    def __init__(self, root):
        self.root = root
        root.title("Topology Viewer")
        root.geometry("1100x650")
        self.icons = {}
        self.chains = []
        nb = ttk.Notebook(root); nb.pack(fill="both", expand=True)
        self.tab_topo = ttk.Frame(nb); self.tab_xl = ttk.Frame(nb)
        nb.add(self.tab_topo, text="Topology"); nb.add(self.tab_xl, text="Excel (input)")

        top = ttk.Frame(self.tab_topo); top.pack(fill="x", padx=8, pady=6)
        ttk.Label(top, text="Row:").pack(side="left")
        self.combo = ttk.Combobox(top, state="readonly", width=70)
        self.combo.pack(side="left", fill="x", expand=True, padx=4)
        self.combo.bind("<<ComboboxSelected>>", lambda e: self.draw())
        
        ttk.Label(top, text="Search:").pack(side="left", padx=(12,0))
        self.search_entry = ttk.Entry(top, width=20)
        self.search_entry.pack(side="left", padx=4)
        self.search_entry.bind("<Return>", lambda e: self.do_search())
        ttk.Button(top, text="Go", command=self.do_search).pack(side="left")
        
        ttk.Label(top, text="VLAN:").pack(side="left", padx=(12,0))
        self.vlan_combo = ttk.Combobox(top, state="readonly", width=15)
        self.vlan_combo.pack(side="left", padx=4)
        self.vlan_combo.bind("<<ComboboxSelected>>", lambda e: self.filter_vlan())
        self.vlan_combo["values"] = []
        self.search_vlans = []
        
        f = ttk.Frame(self.tab_topo); f.pack(fill="both", expand=True)
        self.cv = tk.Canvas(f, bg="white")
        sy = ttk.Scrollbar(f, orient="vertical", command=self.cv.yview)
        sx = ttk.Scrollbar(f, orient="horizontal", command=self.cv.xview)
        self.cv.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.pack(side="right", fill="y"); sx.pack(side="bottom", fill="x")
        self.cv.pack(fill="both", expand=True)

        bar = ttk.Frame(self.tab_xl); bar.pack(fill="x", padx=8, pady=6)
        ttk.Button(bar, text="Open Excel...", command=self.open_file).pack(side="left")
        ttk.Button(bar, text="Load Router Icon...", command=lambda: self.load_icon("router")).pack(side="left", padx=4)
        ttk.Button(bar, text="Load OTN Icon...", command=lambda: self.load_icon("otn")).pack(side="left")
        self.lbl = ttk.Label(bar, text=""); self.lbl.pack(side="left", padx=8)
        g = ttk.Frame(self.tab_xl); g.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(g, show="headings")
        ty = ttk.Scrollbar(g, orient="vertical", command=self.tree.yview)
        tx = ttk.Scrollbar(g, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ty.set, xscrollcommand=tx.set)
        ty.pack(side="right", fill="y"); tx.pack(side="bottom", fill="x")
        self.tree.pack(fill="both", expand=True)

        if os.path.exists(XLSX): 
            self.load(XLSX)
        else: 
            self.lbl.config(text="Excel not found - use Open Excel...")

    def load_icon(self, icon_type):
        path = filedialog.askopenfilename(
            title=f"Select {icon_type.upper()} Icon Image",
            filetypes=[("Image Files", "*.png *.jpg *.jpeg *.gif *.bmp"), ("All Files", "*.*")]
        )
        if path:
            try:
                img = Image.open(path).convert("RGBA")
                img.thumbnail((100, 100), Image.Resampling.LANCZOS)
                self.icons[icon_type] = ImageTk.PhotoImage(img)
                messagebox.showinfo("Success", f"{icon_type.upper()} icon loaded successfully")
                if hasattr(self, 'g_names'):
                    self.render_view()
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load icon: {e}")

    def open_file(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm")])
        if p: 
            self.load(p)

    def load(self, path):
        try: 
            data = read_sheet(path)
        except Exception as e:
            messagebox.showerror("Error", str(e)); 
            return
        self.lbl.config(text=os.path.abspath(path))
        ncol = max((len(r) for r in data), default=0)
        cols = [f"c{i}" for i in range(ncol)]
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = ["#"] + cols
        self.tree.heading("#", text="Row"); 
        self.tree.column("#", width=45, stretch=False)
        for i, c in enumerate(cols):
            self.tree.heading(c, text=chr(65 + i) if i < 26 else str(i + 1))
            self.tree.column(c, width=230, stretch=False)
        self.chains = []
        for n, r in enumerate(data, 1):
            self.tree.insert("", "end", values=[n] + r + [""] * (ncol - len(r)))
            vlan = clean_vlan(r[VLAN_COL]) if len(r) > VLAN_COL else ""
            items, extra_links = to_chain(r[:VLAN_COL] + r[VLAN_COL + 1:])
            if items: 
                self.chains.append((n, items, extra_links, vlan or None))
        self.combo["values"] = [
            f"Row {n}" + (f" [VLAN {v}]" if v else "") + f": {c[0][0]} -> {c[-1][0]}  ({len(c)} nodes)"
            for n, c, _, v in self.chains]

        if self.chains: 
            self.combo.current(0); 
            self.draw()
        else: 
            self.cv.delete("all")
    
    def do_search(self):
        query = self.search_entry.get().strip().upper()
        if not query: 
            return

        matching = []
        for row_num, items, extra_links, vlan in self.chains:
            if query in " ".join(name for name, port in items).upper():
                matching.append((row_num, items, extra_links, vlan))
        if not matching:
            messagebox.showinfo("Search", f"No results for: {query}")
            return

        names, idx, edges = [], {}, {}
        for rn, it, el, vl in matching:
            for nm, _ in it:
                if nm not in idx: 
                    idx[nm] = len(names); 
                    names.append(nm)
            for k in range(1, len(it)):
                a, b, port = idx[it[k - 1][0]], idx[it[k][0]], it[k][1]
                if a == b: 
                    continue
                e = edges.setdefault((min(a, b), max(a, b)), {"first": (a, b), "dirs": set(), "ports": [], "vlans": []})
                e["dirs"].add((a, b))
                if port and port not in e["ports"]: 
                    e["ports"].append(port)
                if vl and vl not in e["vlans"]: 
                    e["vlans"].append(vl)
        n = len(names)

        succ = [[] for _ in range(n)]
        for e in edges.values(): 
            succ[e["first"][0]].append(e["first"][1])
        state, dag = [0] * n, [[] for _ in range(n)]
        sys.setrecursionlimit(max(sys.getrecursionlimit(), 10000))
        def dfs(u):
            state[u] = 1
            for v in succ[u]:
                if state[v] == 1: 
                    continue
                dag[u].append(v)
                if state[v] == 0: 
                    dfs(v)
            state[u] = 2
        for u in range(n):
            if state[u] == 0: 
                dfs(u)
        indeg = [0] * n
        for u in range(n):
            for v in dag[u]: 
                indeg[v] += 1
        src = [u for u in range(n) if indeg[u] == 0]
        deg, topo, stack = indeg[:], [], src[:]
        while stack:
            u = stack.pop(0); 
            topo.append(u)
            for v in dag[u]:
                deg[v] -= 1
                if deg[v] == 0: 
                    stack.append(v)
        layer = [0] * n
        for u in topo:
            for v in dag[u]: 
                layer[v] = max(layer[v], layer[u] + 1)
        for u in reversed(topo):
            if indeg[u] == 0 and dag[u]: 
                layer[u] = min(layer[v] for v in dag[u]) - 1

        lo = min(layer); 
        layer = [l - lo for l in layer]

        nbr = [[] for _ in range(n)]
        for (a, b) in edges: 
            nbr[a].append(b); 
            nbr[b].append(a)
        nl = max(layer) + 1
        cols = [[u for u in range(n) if layer[u] == L] for L in range(nl)]
        yv = [0.0] * n
        def refresh():
            for c in cols:
                for i, u in enumerate(c): 
                    yv[u] = i - (len(c) - 1) / 2
        refresh()
        for sweep in range(8):
            for L in (range(nl) if sweep % 2 == 0 else range(nl - 1, -1, -1)):
                def bary(u):
                    ys = [yv[v] for v in nbr[u] if layer[v] != L]
                    return sum(ys) / len(ys) if ys else yv[u]
                cols[L].sort(key=bary)
                refresh()

        W, X0, GAP = self.CELL_W, 60, 165
        biggest = max(len(c) for c in cols)
        pos = [None] * n
        for L, c in enumerate(cols):
            for i, u in enumerate(c):
                pos[u] = (X0 + W // 2 + L * W, 70 + (i + (biggest - len(c)) / 2) * GAP)
        elist = []
        all_vlans = set()
        for (a, b), e in edges.items():
            i, j = e["first"]
            vlan_str = " | ".join(e["vlans"])
            elist.append((i, j, " | ".join(e["ports"]), vlan_str, len(e["dirs"]) > 1, "#555", e["vlans"]))
            all_vlans.update(e["vlans"])
        
        self.search_vlans = sorted([v for v in all_vlans if v])
        if self.search_vlans:
            self.vlan_combo["values"] = ["همه / All"] + self.search_vlans
            self.vlan_combo.current(0)
        else:
            self.vlan_combo["values"] = []
        
        title = f"Search: {query}  |  Rows: " + ", ".join(str(r) for r, _, _, _v in matching) + f"  |  {n} nodes"
        self.set_graph(names, pos, elist, title, hl=query)

    def filter_vlan(self):
        if not hasattr(self, 'g_edges_original'):
            return
        
        sel_idx = self.vlan_combo.current()
        if sel_idx <= 0:
            self.g_edges = self.g_edges_original[:]
            self.g_vlan_filter = None
        else:
            vlan_filter = self.search_vlans[sel_idx - 1]
            self.g_vlan_filter = vlan_filter
            self.g_edges = []
            for edge in self.g_edges_original:
                if len(edge) >= 7:
                    edge_vlans = edge[6]
                    if vlan_filter in edge_vlans:
                        self.g_edges.append(edge)
                else:
                    self.g_edges.append(edge)
        
        self.render_view()
    
    def set_view(self, items, pos, title, extra_links=None, vlan=None):
        edges = [(i - 1, i, items[i][1], vlan or "", False, "#555", [vlan] if vlan else []) for i in range(1, len(items))]
        
        if extra_links:
            for from_idx, to_device in extra_links:
                to_device_clean = to_device.split('(')[0].strip()
                for target_idx, (target_name, _) in enumerate(items):
                    if to_device_clean in target_name:
                        edges.append((from_idx, target_idx, "", "", False, "#e53935", []))
                        break
        
        self.set_graph([nm for nm, _ in items], pos, edges, title)

    def set_graph(self, names, pos, edges, title, hl=None):
        self.g_names, self.g_pos, self.g_edges = names, [list(p) for p in pos], edges
        self.g_edges_original = edges[:]
        self.g_title, self.g_hl = title, hl
        self.g_vlan_filter = None
        self.render_view()

    def render_view(self):
        cv = self.cv; 
        cv.delete("all")
        names, pos, hl = self.g_names, self.g_pos, self.g_hl
        title_text = self.g_title
        if self.g_vlan_filter:
            title_text += f"  |  Filtered VLAN: {self.g_vlan_filter}"
        cv.create_text(20, 15, text=title_text, anchor="w", font=("Arial", 12, "bold"), fill="#0066cc")
        
        for edge in self.g_edges:
            if len(edge) == 5:
                i, j, port, vlan, both = edge
                color = "#555"
                edge_vlans = []
            elif len(edge) == 6:
                i, j, port, vlan, both, color = edge
                edge_vlans = []
            else:
                i, j, port, vlan, both, color, edge_vlans = edge[0], edge[1], edge[2], edge[3], edge[4], edge[5], edge[6]
            (ax, ay), (bx, by) = pos[i], pos[j]
            
            highlight_edge = False
            if self.g_vlan_filter and edge_vlans and self.g_vlan_filter in edge_vlans:
                highlight_edge = True
            
            line_width = 5 if highlight_edge else 3
            line_color = "#ff6b35" if highlight_edge else color
            
            cv.create_line(ax, ay, bx, by, width=line_width, fill=line_color, arrow="both" if both else "last", arrowshape=(14, 16, 6), smooth=True)
            mx, my = (ax + bx) / 2, (ay + by) / 2
            
            if port and vlan:
                t_port = cv.create_text(mx, my - 18, text=port, font=("Arial", 9, "bold"), fill="#c00000")
                cv.create_rectangle(cv.bbox(t_port), fill="#fffacd", outline="#c00000", width=2)
                cv.tag_raise(t_port)
                
                t_vlan = cv.create_text(mx, my + 12, text=vlan, font=("Arial", 9, "bold"), fill="#0066cc")
                cv.create_rectangle(cv.bbox(t_vlan), fill="#e3f2fd", outline="#0066cc", width=2)
                cv.tag_raise(t_vlan)
            elif port:
                t = cv.create_text(mx, my - 10, text=port, font=("Arial", 10, "bold"), fill="#c00000")
                cv.create_rectangle(cv.bbox(t), fill="#fffacd", outline="#c00000", width=2)
                cv.tag_raise(t)
            elif vlan:
                t = cv.create_text(mx, my - 10, text=vlan, font=("Arial", 10, "bold"), fill="#0066cc")
                cv.create_rectangle(cv.bbox(t), fill="#e3f2fd", outline="#0066cc", width=2)
                cv.tag_raise(t)

        for i, ((x, y), name) in enumerate(zip(pos, names)):
            tags = (f"vnode{i}", "vnode")
            hit = bool(hl) and hl in name.upper()
            is_vlan = name.upper().endswith("-VLAN")
            if hit:
                cv.create_rectangle(x - 80, y - 45, x + 80, y + 75, fill="#fff3a0", outline="#e0a000", width=3, tags=tags)
            elif is_vlan:
                cv.create_rectangle(x - 80, y - 45, x + 80, y + 75, fill="#e3f2fd", outline="#1976d2", width=3, tags=tags)
            ic = classify(name)
            if ic and ic in self.icons: 
                cv.create_image(x, y, image=self.icons[ic], tags=tags)
            elif ic:
                cv.create_oval(x - 30, y - 30, x + 30, y + 30, fill="#90caf9" if ic == "otn" else "#4caf50", outline="#1976d2" if ic == "otn" else "#2e7d32", width=3, tags=tags)
            cv.create_text(x, y + 55, text=name, width=190, font=("Arial", 8, "bold"),
                           fill="#c00000" if hit else ("#1976d2" if is_vlan else "black"), tags=tags)
        cv.tag_bind("vnode", "<ButtonPress-1>", self.node_press)
        cv.tag_bind("vnode", "<B1-Motion>", self.node_move)
        cv.config(scrollregion=cv.bbox("all"))

    def node_press(self, event):
        idx = None
        for t in self.cv.gettags("current"):
            if t.startswith("vnode") and t[5:].isdigit(): 
                idx = int(t[5:])
        self._drag = (idx, self.cv.canvasx(event.x), self.cv.canvasy(event.y))

    def node_move(self, event):
        idx, lx, ly = self._drag
        if idx is None: 
            return
        x, y = self.cv.canvasx(event.x), self.cv.canvasy(event.y)
        self.g_pos[idx][0] += x - lx; 
        self.g_pos[idx][1] += y - ly
        self._drag = (idx, x, y)
        self.render_view()

    def draw(self):
        row, items, extra_links, vlan = self.chains[self.combo.current()]
        W, H = self.CELL_W, self.CELL_H
        pos = []
        for i in range(len(items)):
            line, col = divmod(i, self.PER_LINE)
            if line % 2: 
                col = self.PER_LINE - 1 - col
            pos.append((40 + col * W + 65, 30 + line * H + 50))
        title = f"Row {row}" + (f"  |  VLAN {vlan}" if vlan else "")
        self.set_view(items, pos, title, extra_links=extra_links, vlan=vlan)

def main():
    # Keep default workbook lookup next to the script or packaged EXE.
    app_dir = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
    os.chdir(app_dir)
    root = tk.Tk()
    Viewer(root)
    root.lift(); 
    root.attributes("-topmost", True); 
    root.after(300, lambda: root.attributes("-topmost", False))
    root.mainloop()

if __name__ == "__main__":
    main()
