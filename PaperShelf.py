import sys, os, tempfile, subprocess, shutil, re, csv, json, threading, queue, time
from pathlib import Path
if getattr(sys,"frozen",False):
    if sys.stderr is None: sys.stderr=open(os.devnull,"w")
    if sys.stdout is None: sys.stdout=open(os.devnull,"w")
import tkinter as tk
from tkinter import ttk, filedialog as fd, messagebox as mb
import urllib.request as http
from urllib.parse import quote
from html import unescape
from pypdf import PdfReader
from citeproc import CitationStylesStyle, CitationStylesBibliography, Citation, CitationItem, formatter
from citeproc.source.json import CiteProcJSON
from citeproc_styles import get_style_filepath
from functools import lru_cache

fields = ["Title","Authors","Year","DOI","Journal","Volume","Issue","Pages","Publisher","Type"]
styles = {"APA":"apa","IEEE":"ieee","MLA":"modern-language-association","Vancouver":"vancouver"}
doi_re = re.compile(r'10\.\d{4,9}/[^\s"<>]+',re.I)
def clean(x):
    return " ".join(unescape(re.sub("<[^>]+>", "", str(x or ""))).split())
def doi(x):
    m = doi_re.search(x)
    if not m: return ""
    d = m[0].rstrip(".,;:]}")
    while d.endswith(")") and d.count(")")>d.count("("): d=d[:-1]
    return d
def norm(s):
    return re.sub(r"[\W_]+","",s.casefold())
def lookup(d):
    req = http.Request("https://api.crossref.org/works/"+quote(d,safe=""),headers={"User-Agent":"PaperShelf/1.0"})
    with http.urlopen(req,timeout=10) as f:
        a=json.load(f)["message"]
    def first(k): return clean((a.get(k) or [""])[0])
    authors = "; ".join(clean(p.get("name")) or ", ".join(filter(None,[clean(p.get("family")),clean(p.get("given"))])) for p in a.get("author",[]))
    year=next((str(a[k]["date-parts"][0][0]) for k in ("published-print","published","issued","published-online") if a.get(k,{}).get("date-parts",[[]])[0]),"")
    kind={"proceedings-article":"paper-conference","book-chapter":"chapter","report":"report","book":"book","dissertation":"thesis"}.get(a.get("type"),"article-journal")
    return dict(zip(fields,[first("title"),authors,year,d,first("container-title"),clean(a.get("volume")),clean(a.get("issue")),clean(a.get("page") or a.get("article-number")),clean(a.get("publisher")),kind]))
def scan(path,online):
    r=dict.fromkeys(fields,"")
    r.update(Source=str(path),Location=str(path),Status="Review",Type="article-journal",Use=False)
    try:
        with path.open("rb") as f:
            pdf=PdfReader(f,strict=False)
            info=pdf.metadata or {}
            title=clean(info.get("/Title"))
            text=pdf.pages[0].extract_text() or ""
            lines=[s.strip() for s in text.splitlines() if len(s.strip())>12]
            if not title or title.lower().startswith(("untitled","microsoft word")):
                title=next((s for s in lines[:18] if len(s)>28 and not re.search(r"doi|https?://|copyright|abstract|issn",s,re.I)),"")
            years=re.findall(r"\b(?:19|20)\d{2}\b",text[:1600])
            front=re.split(r"(?im)^\s*(?:references|bibliography)\s*$",text)[0]
            ds=list(dict.fromkeys(doi(m[0]).lower() for m in doi_re.finditer(str(info.get("/doi",""))+" "+str(info.get("/DOI",""))+" "+front)))
            r.update(Title=title,Authors=clean(info.get("/Author")),Year=years[0] if years else "",DOI=ds[0] if ds else "")
        if online and ds:
            meta=lookup(ds[0])
            if len(norm(meta["Title"]))>=12 and norm(meta["Title"]) in norm(front) and meta["Authors"] and meta["Year"] and len(ds)==1:
                r.update(meta,Use=True,Status="Matched")
            elif len(ds)==1:
                r["Status"]="Review DOI / title"
            else: r["Status"]="Multiple DOIs"
        elif not text.strip(): r["Status"]="No text / scan"
        elif not ds: r["Status"]="No DOI"
    except Exception as e: r["Status"]="Review: "+str(e)[:95]
    return r

def csl(r,key):
    x={"id":str(key),"type":r["Type"] or "article-journal","title":r["Title"],"author":[]}
    for p in r["Authors"].split(";"):
        if not p.strip(): continue
        fam,sep,given=p.strip().partition(",")
        x["author"].append({"family":fam.strip(),"given":given.strip()} if sep else {"literal":fam})
    if re.fullmatch(r"\d{4}",r["Year"]): x["issued"]={"date-parts":[[int(r["Year"])]]}
    for k,v in zip(fields[3:9],["DOI","container-title","volume","issue","page","publisher"]):
        if r[k]: x[v]=r[k]
    return x

@lru_cache(maxsize=2048)
def reference(data,style):
    try:
        if style=="Vancouver":
            item=json.loads(data)
            names=[]
            for person in item.get("author",[]):
                initials="".join(w[0].upper() for w in re.findall(r"[^\W\d_]+",person.get("given","")))
                names.append(person.get("literal") or (person.get("family","")+" "+initials).strip())
            authors=", ".join(names[:6])+(", et al" if len(names)>6 else "")
            title=item.get("title","")
            journal=item.get("container-title") or item.get("publisher","")
            year=str(item.get("issued",{}).get("date-parts",[[""]])[0][0])
            volume=item.get("volume","")
            issue=item.get("issue","")
            pages=item.get("page","")
            details=year+(";" if year and (volume or issue) else "")+volume+("("+issue+")" if issue else "")+(":"+pages if pages else "")
            suffix="doi: "+item["DOI"] if item.get("DOI") else ""
            return " ".join(v if v.endswith((".","?","!")) else v+"." for v in [authors,title,journal,details,suffix] if v)
        st=CitationStylesStyle(str(get_style_filepath(styles[style])),validate=False)
        b=CitationStylesBibliography(st,CiteProcJSON([json.loads(data)]),formatter.plain)
        b.register(Citation([CitationItem("1")]))
        return str(b.bibliography()[0])
    except Exception as e: return "Citation unavailable: "+str(e)
def cite(r,s):
    return reference(json.dumps(csl(r,1)),s) if r["Title"] else ""
def filename(r,pattern,keep):
    a=r["Authors"].split(";")[0].strip()
    a=a.split(",")[0] if "," in a else (a.split() or ["Unknown"])[-1]
    if ";" in r["Authors"]: a+=" et al."
    parts={"Author":a,"Year":r["Year"] or "n.d.","Title":r["Title"],"DOI":r["DOI"]}
    s=" - ".join(parts[k] for k in pattern.split(" - ") if parts[k])
    s=re.sub(r'[<>:"/\\|?*\x00-\x1f]'," ",s)
    s=" ".join(s.split()).strip(". ") or "Paper"
    m=re.search(r"(?i)(?:^|[\s_-])(L\d{2,})$",Path(r["Source"]).stem)
    return s[:155].rstrip(". ")+(" - "+m[1] if keep and m else "")+".pdf"
def save_pdf(r,folder,move):
    src=Path(r["Location"])
    if move and os.name!="nt": raise RuntimeError("Rename requires Windows")
    directory=src.parent if move else folder
    stem=Path(r["Proposed"]).stem
    for n in range(1,10001):
        target=directory/(stem+("" if n==1 else f" ({n})")+".pdf")
        if src==target and move and src.is_file(): return src
        try:
            if move: src.rename(target) # Windows refuses an existing target
            else:
                with src.open("rb") as a, target.open("xb") as b:
                    try:
                        shutil.copyfileobj(a,b)
                        b.flush()
                    except Exception:
                        b.close()
                        target.unlink(missing_ok=True)
                        raise
            return target
        except FileExistsError: continue
    raise IOError("Too many duplicate names")

def catalogue(rows,folder):
    dest=Path(tempfile.mkdtemp(prefix="PaperShelf-",dir=folder))
    def safe(x):
        return "'"+x if isinstance(x,str) and x.lstrip().startswith(("=","+","-","@")) else x
    with (dest/"Catalogue.csv").open("w",newline="",encoding="utf-8-sig") as f:
        w=csv.writer(f)
        cols=["Status","Source","Location","Proposed"]+fields
        w.writerow(cols+list(styles))
        for r in rows:
            w.writerow([safe(r[c]) for c in cols]+[safe(cite(r,s)) for s in styles])
    records=[csl(r,i+1) for i,r in enumerate(rows) if r["Title"]]
    (dest/"Zotero.json").write_text(json.dumps(records,ensure_ascii=False,indent=2),encoding="utf-8")
    return dest

if "--check" in sys.argv:
    demo=dict.fromkeys(fields,"")
    demo.update(Title="Sample paper",Authors="Example, Robin",Year="2023",Journal="Sample Journal",Source="abc - L001.pdf")
    assert filename(demo,"Author - Year - Title",True)=="Example - 2023 - Sample paper - L001.pdf"
    assert doi("https://doi.org/10.1234/test.")=="10.1234/test"
    from pypdf import PdfWriter
    with tempfile.TemporaryDirectory() as folder:
        d=Path(folder)
        src=d/"abc - L001.pdf"
        writer=PdfWriter()
        writer.add_blank_page(600,800)
        writer.add_metadata({"/Title":"Sample paper","/Author":"Robin Example"})
        writer.write(str(src))
        sample=scan(src,False)
        assert sample["Title"]=="Sample paper", sample
        sample.update(demo,Source=str(src),Proposed=filename(demo,"Author - Year - Title",True))
        copy1=save_pdf(sample,d,False)
        copy2=save_pdf(sample,d,False)
        assert copy1!=copy2 and copy1.read_bytes()==src.read_bytes()==copy2.read_bytes()
        renamed=save_pdf(sample,d,True)
        assert renamed.is_file() and not src.exists() and renamed not in (copy1,copy2)
        sample.update(Location=str(renamed))
        cat=catalogue([sample],d)
        assert json.loads((cat/"Zotero.json").read_text(encoding="utf-8"))[0]["title"]=="Sample paper"
        assert str(renamed) in (cat/"Catalogue.csv").read_text(encoding="utf-8-sig")
    checks=[s+": "+cite(demo,s) for s in styles]
    assert all("sample paper" in x.lower() for x in checks),checks

root=tk.Tk()
root.title("PaperShelf   /   Research library")
root.geometry("1160x740")
root.minsize(850,580)
root.configure(bg="#eff3f6")
style=ttk.Style()
style.theme_use("clam")
style.configure(".",background="#eff3f6",foreground="#173347",font=("Segoe UI",10))
style.configure("Treeview",background="white",fieldbackground="white",rowheight=30)
style.configure("Treeview.Heading",font=("Segoe UI",10,"bold"),padding=6)
style.configure("TButton",padding=(11,6),background="#dce6ed")
style.configure("Primary.TButton",background="#14665d",foreground="white")
style.map("Primary.TButton",background=[("active","#104e48")])
style.map("Treeview",background=[("selected","#15685e")])
rows=[]
events=queue.Queue()
busy=False
online=tk.BooleanVar(value=True)
keep=tk.BooleanVar(value=True)
pattern=tk.StringVar(value="Author - Year - Title")
fmt=tk.StringVar(value="APA")
status=tk.StringVar(value="Add one PDF, several PDFs or a folder. Only matched papers are checked automatically.")
def frame():
    x=ttk.Frame(root)
    x.pack(fill="x",padx=16,pady=4)
    return x
def button(parent,label,fn,primary=False):
    b=ttk.Button(parent,text=label,command=lambda: None if busy else fn(),style="Primary.TButton" if primary else "TButton")
    b.pack(side="left",padx=3)
def current():
    sel=tree.selection()
    return int(sel[0]) if sel else None
def refresh(i):
    r=rows[i]
    r["Proposed"]=filename(r,pattern.get(),keep.get())
    values=["Yes" if r["Use"] else "-",r["Status"],Path(r["Source"]).name,r["Proposed"],r["Location"]]
    if tree.exists(str(i)): tree.item(str(i),values=values)
    else: tree.insert("", "end",iid=str(i),values=values)
def redraw(*args):
    for i in range(len(rows)): refresh(i)
def select(*args):
    i=current()
    if i is None: return
    r=rows[i]
    detail.set(r["Location"]+"\n"+r["Authors"]+"   |   "+r["DOI"])
    citation.delete("1.0","end")
    citation.insert("1.0",cite(r,fmt.get()))
def task(fn):
    global busy
    busy=True
    def work():
        try: events.put(("done",fn()))
        except Exception as e: events.put(("error",str(e)))
    threading.Thread(target=work,daemon=True).start()
def poll():
    global busy
    try:
        while True:
            k,v=events.get_nowait()
            if k=="row":
                rows.append(v)
                refresh(len(rows)-1)
            elif k=="progress": status.set(v)
            else:
                busy=False
                redraw()
                select()
                status.set(v)
                if k=="error": mb.showerror("PaperShelf",v)
                elif v.startswith("Saved"): mb.showinfo("PaperShelf",v)
    except queue.Empty: pass
    root.after(100,poll)
def add(folder):
    if folder:
        d=fd.askdirectory()
        if not d: return
        paths=sorted(p for p in Path(d).glob("*.pdf") if p.is_file())
    else: paths=list(map(Path,fd.askopenfilenames(filetypes=[("PDF papers","*.pdf")])))
    seen={Path(r[k]) for r in rows for k in ("Source","Location")}
    paths=[p for p in paths if p not in seen]
    use=online.get()
    def work():
        for n,p in enumerate(paths,1):
            events.put(("progress",f"Reading {n} of {len(paths)}   /   {p.name}"))
            events.put(("row",scan(p,use)))
            if use: time.sleep(.5)
        return f"Added {len(paths)} PDFs. Double-click to edit. Click Use to include or exclude a paper."
    task(work)
def toggle(e):
    i=tree.identify_row(e.y)
    if not busy and i and tree.identify_column(e.x)=="#1":
        r=rows[int(i)]
        r["Use"]=not r["Use"]
        refresh(int(i))
def edit(*args):
    i=current()
    if busy or i is None: return
    r=rows[i]
    win=tk.Toplevel(root)
    win.title("Review paper")
    win.transient(root)
    win.grab_set()
    inputs={}
    for n,k in enumerate(fields):
        ttk.Label(win,text=k).grid(row=n,column=0,padx=8,pady=5)
        inputs[k]=tk.StringVar(value=r[k])
        ttk.Entry(win,textvariable=inputs[k],width=72).grid(row=n,column=1,padx=10)
    ttk.Label(win,text="Authors in order, e.g. Smith, Ava; Roy, Sam   |   Type uses CSL names").grid(row=10,column=1,pady=8)
    def fetch():
        d=doi(inputs["DOI"].get())
        if not d: return mb.showwarning("DOI","Enter a DOI first.",parent=win)
        try:
            for k,v in lookup(d).items(): inputs[k].set(v)
        except Exception as e: mb.showerror("Crossref",str(e),parent=win)
    def accept():
        if not inputs["Title"].get().strip(): return mb.showwarning("Title","Enter the title.",parent=win)
        r.update({k:v.get().strip() for k,v in inputs.items()},Use=True,Status="Reviewed")
        refresh(i)
        select()
        win.destroy()
    ttk.Button(win,text="Fetch DOI from Crossref",command=fetch).grid(row=11,column=0,padx=8,pady=10)
    ttk.Button(win,text="Save details and include",command=accept).grid(row=11,column=1)
def apply(mode):
    if not rows: return mb.showinfo("PaperShelf","Add PDFs first.")
    selected=[r for r in rows if r["Use"]]
    if mode and (not selected or any(not r["Title"] for r in selected)):
        return mb.showwarning("Review","Check at least one paper and give each checked paper a title.")
    if mode==2:
        if not mb.askyesno("Rename originals",f"Rename {len(selected)} original PDFs in place? Check the proposed names first. Existing files will be kept."): return
        folder=Path(selected[0]["Location"]).parent
    else:
        d=fd.askdirectory(title="Select destination")
        if not d: return
        folder=Path(d)
    redraw()
    for r in rows: r["Plan"]=r["Proposed"]
    def work():
        count=0
        if mode:
            for r in selected:
                try:
                    p=save_pdf(dict(r,Proposed=r["Plan"]),folder,mode==2)
                    r.update(Location=str(p),Status="Renamed" if mode==2 else "Copied",Use=False)
                    count+=1
                except Exception as e: r["Status"]="Failed: "+str(e)
        events.put(("progress","Writing catalogue and references..."))
        dest=catalogue([dict(r,Proposed=r["Plan"]) for r in rows],folder)
        return "Saved catalogue and Zotero CSL JSON in\n"+str(dest)+(f"\n{count} of {len(selected)} PDFs processed. See Status for details." if mode else "")
    task(work)
def clear():
    tree.delete(*tree.get_children())
    rows.clear()
    citation.delete("1.0","end")
    detail.set("")
    status.set("List cleared. Files remain on disk.")
def openpdf():
    if current() is not None:
        try: os.startfile(rows[current()]["Location"])
        except OSError as e: mb.showerror("Open PDF",str(e))
def copy():
    root.clipboard_clear()
    root.clipboard_append(citation.get("1.0","end-1c"))
tk.Label(root,text="  PaperShelf     /     Research library",font=("Segoe UI",17,"bold"),bg="#153447",fg="white",anchor="w",pady=12).pack(fill="x")
bar=frame()
button(bar,"Add PDFs",lambda:add(False),True)
button(bar,"Add folder",lambda:add(True))
button(bar,"Clear list",clear)
ttk.Checkbutton(bar,text="Send detected DOIs to Crossref for matching",variable=online).pack(side="left",padx=12)
bar=frame()
ttk.Label(bar,text="Filename   ").pack(side="left")
combo=ttk.Combobox(bar,textvariable=pattern,state="readonly",width=32,values=["Author - Year - Title","Year - Author - Title","Title - Year","Author - Year - Title - DOI","Year - DOI - Title"])
combo.pack(side="left")
combo.bind("<<ComboboxSelected>>",redraw)
ttk.Checkbutton(bar,text="Keep L numbers",variable=keep,command=redraw).pack(side="left",padx=12)
ttk.Label(bar,text="Click Use to toggle  /  Double-click to review").pack(side="right")
bottom=ttk.Frame(root)
bottom.pack(side="bottom",fill="x",padx=16,pady=10)
detail=tk.StringVar()
ttk.Label(bottom,textvariable=detail,anchor="w").pack(fill="x")
bar=ttk.Frame(bottom)
bar.pack(fill="x",pady=5)
button(bar,"Open PDF",openpdf)
button(bar,"Edit details",edit)
combo=ttk.Combobox(bar,textvariable=fmt,state="readonly",width=14,values=list(styles))
combo.pack(side="left",padx=8)
combo.bind("<<ComboboxSelected>>",select)
button(bar,"Copy citation",copy)
citation=tk.Text(bottom,height=4,wrap="word",font=("Segoe UI",10),relief="flat",padx=8,pady=5)
citation.pack(fill="x")
bar=ttk.Frame(bottom)
bar.pack(fill="x",pady=8)
button(bar,"Copy checked to folder",lambda:apply(1),True)
button(bar,"Rename checked in place",lambda:apply(2))
button(bar,"Export full catalogue",lambda:apply(0))
ttk.Label(bottom,textvariable=status,wraplength=820).pack(anchor="w")
box=ttk.Frame(root)
box.pack(fill="both",expand=True,padx=16,pady=6)
cols=["Use","Status","Original filename","Proposed filename","Current location"]
tree=ttk.Treeview(box,columns=cols,show="headings",selectmode="browse")
for k,w in zip(cols,[55,160,230,440,320]):
    tree.heading(k,text=k)
    tree.column(k,width=w,minwidth=w)
for orient,side,axis in [("vertical","right","y"),("horizontal","bottom","x")]:
    scroll=ttk.Scrollbar(box,orient=orient,command=getattr(tree,axis+"view"))
    scroll.pack(side=side,fill=axis)
    tree.configure(**{axis+"scrollcommand":scroll.set})
tree.pack(fill="both",expand=True)
tree.bind("<<TreeviewSelect>>",select)
tree.bind("<Button-1>",toggle)
tree.bind("<Double-1>",edit)
root.protocol("WM_DELETE_WINDOW",lambda: mb.showinfo("PaperShelf","Wait for processing to finish.") if busy else root.destroy())
if "--check" in sys.argv:
    root.withdraw()
    rows.append(sample)
    refresh(0)
    tree.selection_set("0")
    select()
    root.update()
    root.destroy()
    Path(sys.argv[-1]).write_text("\n".join(checks),encoding="utf-8")
else:
    poll()
    root.mainloop()
