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
    return re.sub(r"[\W_]+","",unicodedata.normalize("NFKD",s.casefold()))
import hashlib, unicodedata
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

@lru_cache(maxsize=256)
def crossref(endpoint):
    req=http.Request("https://api.crossref.org/works"+endpoint,headers={"User-Agent":"PaperShelf/3.2"})
    with http.urlopen(req,timeout=12) as f:
        return json.load(f)["message"]

def lookup(d):
    return record(crossref("/"+quote(d,safe="/")))

def record(a):
    d=a.get("DOI","")
    def first(k): return clean((a.get(k) or [""])[0])
    authors = "; ".join(clean(p.get("name")) or ", ".join(filter(None,[clean(p.get("family")),clean(p.get("given"))])) for p in a.get("author",[]))
    year=next((str(a[k]["date-parts"][0][0]) for k in ("published-print","published","issued","published-online") if a.get(k,{}).get("date-parts",[[]])[0]),"")
    kind={"proceedings-article":"paper-conference","book-chapter":"chapter","report":"report","book":"book","dissertation":"thesis"}.get(a.get("type"),"article-journal")
    return dict(zip(fields,[first("title"),authors,year,d,first("container-title"),clean(a.get("volume")),clean(a.get("issue")),clean(a.get("page") or a.get("article-number")),clean(a.get("publisher")),kind]))
def identify(r,front,ds):
    title=norm(r["Title"])
    body=norm(front[:4500])
    def agrees(meta):
        key=norm(meta["Title"])
        return len(key)>=14 and (key==title or key in body)
    errors=[]
    matches={}
    for d in ds[:3]:
        try:
            meta=lookup(d)
            if agrees(meta): matches[meta["DOI"]]=meta
        except Exception as e: errors.append(str(e))
    if not matches and len(title)>=18:
        try:
            results=crossref("?query.title="+quote(r["Title"][:300])+"&rows=5")["items"]
            for a in results:
                meta=record(a)
                if agrees(meta): matches[meta["DOI"]]=meta
        except Exception as e: errors.append(str(e))
    if len(matches)==1:
        meta=next(iter(matches.values()))
        direct=meta["DOI"].lower() in ds
        confident=direct or (len(norm(meta["Title"]))>=35 and
            (norm(meta["Title"]) in body or
             (r["Year"]==meta["Year"] and norm(meta["Authors"].split(",")[0]) in norm(r["Authors"]))))
        complete=all(meta.get(k) for k in ("Title","Authors","Year","DOI"))
        if meta["Type"]=="article-journal":
            complete=complete and bool(meta["Journal"])
        r.update(meta,Use=bool(confident and complete),Status=("DOI match" if direct else "Title match") if confident and complete else "Review match")
    elif len(matches)>1: r["Status"]="Multiple matches"
    else: r["Status"]="Review lookup" if errors else "No verified match"

def candidates(text):
    text=text.replace("\u00ad","").replace("\u200b","")
    text=re.sub(r"\b10\s*\.\s*(\d{4,9})\s*/\s*",r"10.\1/",text)
    joined=re.sub(r"(?i)(10\.\d{4,9}/[\w./-]*?)\s*(?:\.\s+|\s+\.)(\d+)",r"\1.\2",text)
    joined=re.sub(r"(?i)(10\.\d{4,9}/)\s+",r"\1",joined)
    return list(dict.fromkeys(doi(m[0]).lower() for m in doi_re.finditer(joined)))

def duplicates(rows):
    hashes,ids={},{}
    for i,r in enumerate(rows):
        key=r.get("Digest")
        d=r["DOI"].lower()
        note=""
        if key and key in hashes: note="Same file as #"+str(hashes[key])
        elif d and d in ids: note="Same DOI as #"+str(ids[d])
        if note and note!=r.get("Duplicate"): r["Use"]=False
        r["Duplicate"]=note
        if key: hashes.setdefault(key,i+1)
        if d: ids.setdefault(d,i+1)

def ocr_page(path,index,paragraphs=False):
    import pypdfium2 as pdfium
    from PIL import ImageOps
    from tesserocr import PyTessBaseAPI, PSM, RIL, iterate_level
    with pdf_guard, pdfium.PdfDocument(str(path)) as doc:
        page=doc[index]
        width,height=page.get_size()
        bitmap=page.render(scale=min(300/72,3500/max(width,height)),grayscale=True)
        image=ImageOps.autocontrast(bitmap.to_pil().copy())
        bitmap.close()
        page.close()
    data=str(Path(__file__).resolve().parent/"tessdata")
    best=[]
    best_score=-1
    with PyTessBaseAPI(path=data,lang="eng",psm=PSM.AUTO) as api:
        for angle in (0,180,90,270):
            view=image.rotate(angle,expand=True) if angle else image
            api.SetImage(view)
            api.Recognize()
            lines=[]
            level=RIL.PARA if paragraphs else RIL.TEXTLINE
            it=api.GetIterator()
            if it:
                for line in iterate_level(it,level):
                    try:
                        value=(line.GetUTF8Text(level) or "").strip()
                        x,y,right,bottom=line.BoundingBox(level)
                        if value: lines.append((value,y,bottom-y))
                    except (RuntimeError,TypeError): continue
            score=api.MeanTextConf() if lines else 0
            if score>best_score: best,best_score=lines,score
            if score>=68 or (not lines and image.getextrema()[0]>230): break
    return best,best_score

def byline(line):
    line=re.sub(r"^(?:by|authors?)\s*:?\s+","",line,flags=re.I)
    line=re.sub(r"[\d*†‡¹²³]+","",line)
    if re.search(r"@|https?|university|institute|faculty|journal|department|abstract|received|copyright|published|school of|engineering|laboratory|keywords|volume",line,re.I):
        return ""
    names=[]
    for part in re.split(r"\s*(?:[,;&]|\band\b)\s*",line):
        words=part.strip().split()
        if not words: continue
        if not 2<=len(words)<=6 or not all(w[0].isupper() or w in ("van","de","der","da","von") for w in words): return ""
        names.append(words[-1]+", "+" ".join(words[:-1]))
    return "; ".join(names)

def scan_fields(lines):
    possible=[]
    for i,(s,y,h) in enumerate(lines[:22]):
        if re.match(r"^(abstract|keywords|introduction)\b",s,re.I): break
        if len(norm(s))<9 or re.search(r"doi\b|https?://|www\.|issn|copyright|journal of|published|university|volume\b|^vol\.|^by\b|@|10\.\d{4,}/",s,re.I): continue
        possible.append((h*(1+min(len(s),65)/120)/(1+i*.03),i))
    if not possible: return "",""
    idx=max(possible)[1]
    start=end=idx
    valid={i for _,i in possible}
    def related(n,m):
        s,y,h=lines[n]
        return (abs(h-lines[idx][2])<=lines[idx][2]*.28 and
                abs(y-lines[m][1])<2.4*lines[idx][2] and not re.search(r",.*\band\b|^authors?\b",s,re.I))
    while start-1 in valid and idx-start<2 and related(start-1,start): start-=1
    while end+1 in valid and end-start<3 and related(end+1,end):
        if byline(lines[end+1][0]) and re.search(r"\band\b|,|;",lines[end+1][0]): break
        end+=1
    title=" ".join(t[0] for t in lines[start:end+1])
    authors=""
    for s,_,_ in lines[end+1:end+6]:
        if re.match("abstract|keywords|introduction",s,re.I): break
        authors=byline(s)
        if authors: break
    return title,authors

def read_scan(path,count):
    best=None
    for i in range(min(count,2)):
        lines,confidence=ocr_page(path,i)
        text="\n".join(t[0] for t in lines)
        title,authors=scan_fields(lines)
        years=re.findall(r"\b(?:19|20)\d{2}\b",text[:1800])
        rank=bool(title)+2*bool(authors)+bool(years)+2*bool(candidates(text[:2500]))
        if best is None or rank>best[0]:
            best=(rank,text,title,authors,confidence,i+1)
        if title and (authors or candidates(text[:2500])): break
    return best[1:]

def quick_scan(path,online,ocr=True):
    r=dict.fromkeys(fields,"")
    r.update(Source=str(path),Location=str(path),Status="Review",Type="article-journal",Use=False)
    try:
        with path.open("rb") as f:
            r["Digest"]=hashlib.file_digest(f,"sha256").hexdigest()
            f.seek(0)
            pdf=PdfReader(f,strict=False)
            info=pdf.metadata or {}
            title=clean(info.get("/Title"))
            if not plausible(title): title=""
            authors=clean(info.get("/Author"))
            try: text=pdf.pages[0].extract_text() or ""
            except Exception: text=""
            if ocr and len(norm(text))<70:
                r["OCR"]="Started"
                recovered,heading,names,score,page=read_scan(path,len(pdf.pages))
                r["OCR"]=f"Page {page} ({score}%)"
                if recovered:
                    text=recovered+"\n"+text
                    title=heading or title
                    authors=names or authors
                    r["Excerpt"]=recovered[:2500]
            lines=[s.strip() for s in text.splitlines() if len(s.strip())>12]
            if not title or title.lower().startswith(("untitled","microsoft word")):
                title=next((s for s in lines[:18] if len(s)>28 and plausible(s) and not re.search(r"doi|https?://|copyright|abstract|issn",s,re.I)),"")
            years=re.findall(r"\b(?:19|20)\d{2}\b",text[:1600])
            if r.get("OCR"):
                date_text=doi_re.sub("",text)
                years=re.findall(r"(?i)(?:published|copyright|©|publication date)[^\n]{0,32}?\b((?:19|20)\d{2})\b",date_text) or re.findall(r"\b(?:19|20)\d{2}\b",date_text[:2000])
            front=re.split(r"(?im)^\s*(?:references|bibliography)\s*$",text)[0]
            extras=[str(info.get(k,"")) for k in ("/doi","/DOI","/Subject")]
            for link in (pdf.pages[0]["/Annots"] if "/Annots" in pdf.pages[0] else []) or []:
                try: extras.append(str(link.get_object()["/A"]["/URI"]))
                except Exception: pass
            ds=candidates(front+"\n"+"\n".join(extras))
            r.update(Title=title,Authors=authors,Year=years[0] if years else "",DOI="",Detected="; ".join(ds))
        if online: identify(r,front,ds)
        elif not text.strip(): r["Status"]="No text / scan"
        else: r["Status"]="Offline review"
        if r.get("OCR"):
            if not r["DOI"] and len(ds)==1:
                r["DOI"]=ds[0]
                r["Unverified"]=True
            if score<60 or not r["Use"]:
                r.update(Use=False,Status="Review OCR" if text.strip() else "OCR unreadable")
            else: r["Status"]="OCR "+r["Status"]
    except Exception as e: r["Status"]=("OCR error: " if r.get("OCR") else "Review: ")+str(e)[:95]
    return r


from urllib.parse import urlencode
from difflib import SequenceMatcher

def plausible(s):
    return (len(norm(s))>=10 and not re.search(
        r"(?i)^(?:user$|untitled|abstract\b|metadata of the article|microsoft |https?://|proceedings of|(?:\d+(?:th|st|nd|rd)?\s+)?(?:world |international )?conference on|journal of|section [a-z]\b)|\.(?:fm|docx?|pdf|tex|pptx?)$|\.{3}|…|@|issn|copyright|^doi\b",s))

def author_ok(s):
    return bool(s and s.casefold() not in ("user","unknown","tester","admin","administrator","crb","owner","author","default","system") and
                not re.fullmatch(r"[A-Z]{1,5}|\d+|.*@.*",s))

def file_hints(path):
    s=re.sub(r"(?i)(?:[\s_-]+L\d{2,})(?:\s*\(\d+\))?$","",path.stem)
    year=re.search(r"(?<!\d)(19\d\d|20\d\d)(?!\d)",s)
    parts=re.split(r"\s+-\s+",s)
    if len(parts)>2 and year and year[0] in parts[:2]: s=" ".join(parts[2:])
    s=re.sub(r"(?i)(?:[_ -](?:compress(?:ed)?|main|final|copy))+$","",s)
    s=re.sub(r"^(?:19|20)\d\d[\s_-]*","",s)
    s=re.sub(r"[_-]+"," ",s).strip()
    s=re.sub(r"(?<=[a-z])(?=[A-Z])"," ",s)
    return (s if plausible(s) and len(s.split())>=4 and not re.match(r"1 s2\.0",s) else "",year[0] if year else "")

cooldown={}
def external_records(provider,title):
    if cooldown.get(provider,0)>time.monotonic():
        raise http.HTTPError("","429","Rate limited",{},None)
    if provider=="OpenAlex":
        params={"filter":"title.search:"+title[:220],"per_page":5}
        if os.getenv("OPENALEX_API_KEY"): params["api_key"]=os.environ["OPENALEX_API_KEY"]
        url="https://api.openalex.org/works?"+urlencode(params)
    else:
        url="https://api.semanticscholar.org/graph/v1/paper/search?"+urlencode(
            {"query":title[:220],"limit":5,"fields":"title,year,authors,externalIds,journal,venue"})
    req=http.Request(url,headers={"User-Agent":"PaperShelf/3.2"})
    if provider=="Semantic Scholar" and os.getenv("SEMANTIC_SCHOLAR_API_KEY"):
        req.add_header("x-api-key",os.environ["SEMANTIC_SCHOLAR_API_KEY"])
    with http.urlopen(req,timeout=9) as f: data=json.load(f)
    for a in data.get("results",data.get("data",[])):
        b=a.get("biblio") or a.get("journal") or {}
        src=(a.get("primary_location") or {}).get("source") or {}
        names=[(x.get("author") or {}).get("display_name") for x in a.get("authorships",[])] or [x.get("name") for x in a.get("authors",[])]
        people=[]
        for name in filter(None,names):
            given,_,last=clean(name).rpartition(" ")
            people.append(last+", "+given if given else last)
        pages=b.get("pages") or "-".join(str(b[k]) for k in ("first_page","last_page") if b.get(k))
        values=[a.get("title"),"; ".join(people),a.get("publication_year") or a.get("year"),
                doi(a.get("doi") or (a.get("externalIds") or {}).get("DOI") or ""),
                src.get("display_name") or b.get("name") or a.get("venue"),b.get("volume"),b.get("issue"),pages,
                src.get("host_organization_name"),"article-journal"]
        yield dict(zip(fields,map(clean,values)))

def fallback(r,titles,ds,body):
    if r["Status"]=="Multiple matches": return
    for provider in ("OpenAlex","Semantic Scholar"):
        if not titles: break
        try:
            hits=[]
            for m in external_records(provider,titles[0]):
                t=norm(m["Title"])
                if len(t)<14: continue
                similarity=max(SequenceMatcher(None,t,norm(v)).ratio() for v in titles)
                if similarity<.91 and t not in body: continue
                hits.append(m)
            if len(hits)>1:
                r.update(Status="Multiple matches",Use=False)
                return
            if hits:
                m=hits[0]
                exact=norm(m["Title"]) in body or norm(m["Title"])==norm(r["Title"])
                certain=bool(exact and m["DOI"].lower() in ds and m["Authors"] and m["Year"])
                if not certain and r.get("Provider"): continue
                r.update(m,Provider=provider,Status=provider if certain else "Review match",Use=certain,Unverified=False)
                return
        except Exception as e:
            if str(getattr(e,"code",""))=="429": cooldown[provider]=time.monotonic()+60
            r["Notes"]=r.get("Notes","")+" "+provider+" unavailable ("+str(getattr(e,"code","network"))+")."

def scan_paper(path,online,ocr=True):
    r=quick_scan(path,online,ocr)
    if r.get("Use"):
        r["Provider"]="Crossref"
        return r
    if not r.get("Digest"): return r
    hint,year=file_hints(path)
    if not author_ok(r["Authors"]): r["Authors"]=""
    if not plausible(r["Title"]): r["Title"]=""
    if not r["Year"]: r["Year"]=year
    if r["Status"]=="Review match": r["Provider"]="Crossref"
    titles=[]
    text=[]
    ds=r.get("Detected","").split("; ") if r.get("Detected") else []
    def add_title(s):
        if plausible(s) and s not in titles: titles.append(s)
    try:
        with path.open("rb") as stream:
            pdf=PdfReader(stream,strict=False)
            count=min(5,len(pdf.pages))
            for n in range(count):
                try: fragment=pdf.pages[n].extract_text() or ""
                except Exception: fragment=""
                front=re.split(r"(?im)^\s*(references|bibliography)\s*$",fragment)[0][:5000]
                text.append(front)
                ds.extend(candidates(front))
                if n<2 or not titles:
                    lines=[clean(s) for s in front[:1600].splitlines() if clean(s)]
                    for j,s in enumerate(lines[:15]):
                        if re.match("(?i)abstract|introduction|keywords",s): break
                        if plausible(s) and 3<len(s.split())<28 and not s.endswith("."):
                            add_title(s)
                            if j+1<len(lines) and byline(lines[j+1]):
                                if not r["Authors"]: r["Authors"]=byline(lines[j+1])
                                if not r["Title"]: r["Title"]=s
                                break
        r["PagesRead"]=count
        if not r["Title"]: r["Title"]=hint or next(iter(titles),"")
        if not r["Year"]:
            match=re.search(r"\b(?:19|20)\d{2}\b",doi_re.sub("","\n".join(text)[:4500]))
            if match: r["Year"]=match[0]
        if ocr and not r.get("Provider") and count:
            for n in range(count):
                if r.get("OCR","").startswith(f"Page {n+1} "): continue
                if n>=2 and (len(norm(text[n]))>100 or (ds and r.get("Excerpt") and r["Title"] and r["Authors"])): continue
                lines,score=ocr_page(path,n)
                s="\n".join(t[0] for t in lines)
                if not s: continue
                if not r["Year"]:
                    printed=re.search(r"\b(?:19|20)\d{2}\b",doi_re.sub("",s[:1800]))
                    if printed: r["Year"]=printed[0]
                heading,names=scan_fields(lines)
                ds.extend(candidates(s[:3000]))
                text.append(s[:4000])
                r.update(OCR=f"Page {n+1} ({score}%)",Excerpt=s[:2500])
                if plausible(heading) and score>=55:
                    add_title(heading)
                    if names and author_ok(names) and (n<2 or not r["Title"]):
                        r.update(Title=heading,Authors=names)
                        if ds: break
                    if not r["Title"]: r["Title"]=heading
        ds=list(dict.fromkeys(ds))
        r["Detected"]="; ".join(ds)
        titles=list(dict.fromkeys(s for s in [r["Title"],hint,*titles] if plausible(s)))[:4]
        body="\n".join(text)
        if online:
            previous=r.copy()
            for title in (titles[:2] or [""]):
                trial=dict(r,Title=title,Use=False)
                identify(trial,body,ds)
                if trial["Use"] or trial["Status"]=="Review match":
                    r.update(trial,Provider="Crossref",Unverified=False)
                    break
                if trial["Status"]=="Multiple matches": r["Status"]="Multiple matches"
            if not r["Use"]: fallback(r,titles,ds,norm(body[:5000]))
            if not r["Use"] and previous.get("Status")=="Multiple matches":
                r["Status"]="Multiple matches"
        if not r["DOI"] and len(ds)==1: r.update(DOI=ds[0],Unverified=True)
        if r["Use"] and r.get("OCR") and r.get("Status","").startswith("Title") and not r["DOI"].lower() in ds:
            r.update(Use=False,Status="Review match")
        if r["Use"] and r.get("OCR") and re.search(r"\((?:[0-9]|[1-5][0-9])%\)",r["OCR"]):
            r.update(Use=False,Status="Review OCR")
    except Exception as e: r.update(Use=False,Notes="Deep scan: "+str(e)[:160])
    return r


def write_state(path,items,batches):
    path.parent.mkdir(parents=True,exist_ok=True)
    tmp=path.with_suffix(".tmp")
    with tmp.open("w",encoding="utf8") as f:
        json.dump({"papers":items,"undo":batches},f,ensure_ascii=False)
        f.flush()
        os.fsync(f.fileno())
    tmp.replace(path)

def read_state(path):
    data=json.loads(path.read_text(encoding="utf8"))
    return data["papers"],data["undo"]

def unchanged(src,digest):
    if src.is_symlink() or not digest: return False
    with src.open("rb") as f: return hashlib.file_digest(f,"sha256").hexdigest()==digest

def restore_batch(items,batch):
    failures=[]
    for entry in batch[::-1]:
        before,after,digest=entry
        src,dest=Path(after),Path(before)
        try:
            if src.parent!=dest.parent or src.suffix.lower()!=".pdf" or dest.suffix.lower()!=".pdf":
                raise ValueError("Invalid rename record")
            if dest.exists(): raise FileExistsError("Original name occupied")
            if not unchanged(src,digest): raise ValueError("File changed")
            if os.name=="nt": src.rename(dest)
            elif "--check" in sys.argv:
                os.link(src,dest)
                src.unlink()
            else: raise RuntimeError("Windows required")
            for r in items:
                if r["Location"]==after: r.update(Location=before,Status="Restored",Use=False)
            batch.remove(entry)
        except Exception as e: failures.append(src.name+" — "+str(e))
    return failures

def needs_review(r):
    return r["Status"]!="Missing file" and not r.get("Duplicate") and r["Status"] not in ("Reviewed","Copied","Restored","Renamed") and (not r.get("Provider") or r["Status"].startswith(("Review","Multiple","Failed")))

def render_page(path,n,width):
    import pypdfium2 as pdfium
    with pdf_guard, pdfium.PdfDocument(str(path)) as doc:
        page=doc[n]
        w,h=page.get_size()
        bitmap=page.render(scale=min(width/max(w,1),3000/max(w,h,1)))
        image=bitmap.to_pil().copy()
        bitmap.close()
        page.close()
        return image,len(doc)



# Standard designations collected from the cover, filename and catalogue.
orgs={"NBC":"Department of Urban Development and Building Construction, Nepal",
      "IS":"Bureau of Indian Standards","ACI":"American Concrete Institute",
      "ASTM":"ASTM International","ASCE":"American Society of Civil Engineers"}
def standard(text):
    s=re.sub(r"[–—−_]","-",text.upper())
    s=re.sub(r"\bNEPAL (?:NATIONAL )?BUILDING CODE\b","NBC",s)
    s=re.sub(r"\bINDIAN STANDARD(?: CODE)?\b","IS",s)
    s=re.sub(r"\bI\.\s*S\.\s*","IS ",s)
    s=re.sub(r"\bASCE\s*/\s*SEI","ASCE",s)
    s=re.sub(r"\bACI\s*/\s*TMS","ACI",s)
    match=re.search(r"(?<![A-Z0-9])(NBC|IS|ACI|ASTM|ASCE)\s*[-:]?\s*(?:NO\.?\s*)?([A-Z]?\s*\d{1,5}(?:\.\d+)?[A-Z]{0,2}(?:\s*/\s*[A-Z]?\d+M)?)(?![A-Z0-9])(?:\s*[-(]?\s*PART\s*[-:]?\s*(\d+)\s*\)?)?(?:\s*[:/-]\s*((?:19|20)\d\d|\d\d)(?!\d)|\s+((?:19|20)\d\d)\b)?",s)
    if not match: return "","",""
    family,num,part,ed,yr=match.groups()
    num=re.sub(r"\s+","",num)
    if family=="IS" and (not num.isdigit() or len(num)<3 or not re.search(r"\bIS\s*[-:]?\s*"+num+r"\b",s)): return "","",""
    if family=="NBC" and not re.fullmatch(r"\d{3}",num): return "","",""
    ed=ed or yr or ""
    year=ed if len(ed)==4 else ""
    label=family+" "+num+(" (Part "+part+")" if part else "")+((":" if family in ("IS","NBC") else "-")+ed if ed else "")
    return label,family,year

def tag_standard(r,cover=""):
    name=Path(r["Source"]).stem
    found=standard(name)
    if not found[0]:
        for line in (cover[:1200]+"\n"+r.get("Title","")).splitlines()[:28]:
            if re.match(r"(?i)^\s*(?:(?:nepal|indian|standard|code|designation|national|building|of|practice|for)\b[\s:.-]*)*(?:NBC|IS\b|IS\d|ACI|ASTM|ASCE|Nepal (?:National )?Building Code|Indian Standard)",line):
                found=standard(line)
                if found[0]: break
    if not found[0] and re.match(r"(?i)^456[_-]2000(?:\D|$)",name):
        found=standard("IS 456:2000")
    label,family,year=found
    if not label: return
    if r.get("Provider")=="Manual": return
    if r.get("DOI") and not r.get("Unverified") and not standard(r.get("Title",""))[0]: return
    r["Standard"]=label
    if r.get("Imported") and r["Status"] in ("Renamed","Copied","Reviewed","Restored"): return
    r.update(Type="report",Publisher=orgs[family],Authors=orgs[family],Year=year or r["Year"])
    if not plausible(r["Title"]) or re.match(r"(?i)^(fig(?:ure)?\.?|table|plate)\s*\d|^.{0,3}\d.*[|;]",r["Title"]) or r["Title"]==name:
        r["Title"]=label
    if r["Status"] not in ("Renamed","Copied","Restored","Missing file"):
        r.update(Status="Review standard",Use=False)

def read_cover(path):
    with path.open("rb") as f:
        pdf=PdfReader(f,strict=False)
        return (pdf.pages[0].extract_text() or "")[:8000]

def scan(path,online,ocr=True):
    try: cover=read_cover(path)
    except Exception: cover=""
    hit=standard(path.stem)[0] or standard(cover[:180])[0]
    r=scan_paper(path,online and not hit,ocr)
    r["SearchText"]=cover
    tag_standard(r,cover+"\n"+r.get("Excerpt",""))
    return r

def library_search(r,q,scope):
    if not q.strip(): return True
    keys={"Author":["Authors"],"Topic":["Title","Journal","Standard","SearchText","Excerpt","Source"],
          "Code":["Standard"]}.get(scope,fields+["Standard","Source","Location","SearchText","Excerpt"])
    text=" ".join(str(r.get(k,"")) for k in keys)
    tokens=re.sub(r"[\W_]+"," ",unicodedata.normalize("NFKD",text.casefold()).encode("ascii","ignore").decode())
    if re.search(r"\bfvds?\b|\bfluid viscous dampers?\b",tokens): text+=" FVD fluid viscous damper"
    body=norm(text)
    return any(all(norm(word) in body for word in part.split()) for part in q.split(",") if part.strip())

def local_pdf(value):
    p=Path(value)
    if not p.is_absolute() or p.suffix.lower()!=".pdf" or ".." in p.parts or str(p).startswith(("\\\\","//")) or ":" in p.name:
        raise ValueError("Expected an absolute local PDF path")
    return p

def load_catalogue(path,existing):
    wb=load_workbook(path,read_only=True,data_only=True,keep_links=False)
    items=[]
    problems=[]
    known={Path(r["Location"]):r for r in existing}
    try:
        sheet=wb["Papers"] if "Papers" in wb.sheetnames else wb.active
        data=sheet.iter_rows(values_only=True)
        cols=[str(v).strip() for v in next(data)]
        if not {"Source","Location","Status","Title","Authors","Year","DOI"}<=set(cols):
            raise ValueError("Select a PaperShelf Catalogue.xlsx with Source and Location columns.")
        for n,values in enumerate(data,2):
            if not any(values): continue
            a={k:str(v or "").strip() for k,v in zip(cols,values)}
            try:
                src=local_pdf(a["Source"])
                loc=local_pdf(a["Location"])
                r={k:a.get(k,"") for k in fields+["Detected","OCR","Provider","Notes","Standard"]}
                r.update(Source=str(src),Location=str(loc),Status=a["Status"],Use=False,Imported=True)
                if loc.is_file() and not loc.is_symlink():
                    with loc.open("rb") as f:
                        if b"%PDF-" not in f.read(1024): raise ValueError("Not a PDF")
                        f.seek(0)
                        r["Digest"]=hashlib.file_digest(f,"sha256").hexdigest()
                else: r.update(Status="Missing file")
                if a["Status"]=="Renamed" and src!=loc and src.parent==loc.parent and r.get("Digest"):
                    r["Legacy"]=str(src)
                    r["LegacyLocation"]=str(loc)
                if loc in known:
                    prior=known[loc]
                    if r.get("Legacy") and prior.get("Digest")==r["Digest"]:
                        prior["Legacy"]=str(src)
                        prior["LegacyLocation"]=str(loc)
                    continue
                r["Type"]=r["Type"] or "article-journal"
                if r["Status"] in ("Review OCR","OCR unreadable"): r["Unverified"]=True
                tag_standard(r)
                items.append(r)
                known[loc]=r
            except Exception as e: problems.append(f"Row {n} — {e}")
    finally: wb.close()
    return items,problems

def legacy_rows(records):
    eligible=[]
    occupied=[]
    used=set()
    for r in records:
        if not r.get("Legacy") or r["Location"]!=r.get("LegacyLocation",r["Location"]): continue
        before=local_pdf(r["Legacy"])
        now=local_pdf(r["Location"])
        if before==now: continue
        if before.parent!=now.parent or before.exists() or before in used or not now.is_file() or now.is_symlink() or not r.get("Digest"):
            occupied.append(str(now))
            continue
        eligible.append([str(before),str(now),r["Digest"]])
        used.add(before)
    return eligible,occupied

def citation_files(dest,records):
    refs=[r for r in records if r["Title"]]
    if not refs: raise ValueError("No titles available for citations")
    for style in styles:
        entries=[cite(r,style) for r in refs]
        if style in ("IEEE","Vancouver"):
            entries=[(f"[{i}] " if style=="IEEE" else f"{i}. ")+re.sub(r"^\[1\]\s*","",s) for i,s in enumerate(entries,1)]
        (dest/(style+".txt")).write_text("\n\n".join(entries),encoding="utf-8-sig")
    (dest/"Zotero.json").write_text(json.dumps([csl(r,i) for i,r in enumerate(refs,1)],ensure_ascii=False,indent=2),encoding="utf8")
    return len(refs)

def md_grid(data):
    if not data or len(data)<2: return ""
    size=max(map(len,data))
    if size<2: return ""
    def row(values):
        return "| "+" | ".join(str(v or "").strip().replace("\n"," ").replace("|",r"\|") for v in list(values)+[""]*(size-len(values)))+" |"
    return "\n".join([row(data[0]),row(["---"]*size),*(row(x) for x in data[1:])])

def ocr_layout(path,n):
    from tesserocr import PyTessBaseAPI,PSM,RIL,iterate_level
    pic,_=render_page(path,n,2150)
    with PyTessBaseAPI(path=str(Path(__file__).resolve().parent/"tessdata"),lang="eng",psm=PSM.SPARSE_TEXT) as api:
        api.SetImage(pic)
        api.Recognize()
        it=api.GetIterator()
        cells=[]
        if it:
            for line in iterate_level(it,RIL.TEXTLINE):
                try:
                    val=(line.GetUTF8Text(RIL.TEXTLINE) or "").strip()
                    x,y,x1,y1=line.BoundingBox(RIL.TEXTLINE)
                    if val: cells.append(((y+y1)//2,x,val))
                except (RuntimeError,TypeError): pass
    groups=[]
    for y,x,v in sorted(cells):
        if not groups or y-groups[-1][0]>14: groups.append((y,[]))
        groups[-1][1].append((x,v))
    text=[]
    block=[]
    tables=[]
    for _,group in groups+[(0,[])]:
        values=[v for x,v in sorted(group)]
        if values: text.append("   ".join(values))
        if block and (len(values)!=len(block[0]) or len(values)<2):
            if len(block)>=2: tables.append(md_grid(block))
            block=[]
        if len(values)>=2: block.append(values)
    return "\n".join(text),tables


def markdown_pdf(dest,r,num,ocr=True,images=True):
    import pdfplumber
    path=local_pdf(r["Location"])
    if not unchanged(path,r.get("Digest")): raise ValueError("File changed or missing")
    key=f"paper-{num:04}"
    out=dest/(key+".md")
    title=r["Title"] or path.stem
    issues=[]
    searchable=[]
    with pdfplumber.open(path) as doc, out.open("w",encoding="utf8") as f:
        f.write(f"# {title}\n\n{cite(r,'APA')}\n\nSource file · {path.name}\n\n")
        if r.get("Standard"): f.write("Standard · "+r["Standard"]+"\n\n")
        for n,page in enumerate(doc.pages):
            f.write(f"## Page {n+1}\n\n")
            try:
                raw=page.extract_text() or ""
                tables=[md_grid(t) for t in page.extract_tables()]
                captions=[s.strip() for s in raw.splitlines() if re.match(r"(?i)^\s*(?:fig(?:ure)?\.?|table|plate)\s*\d+",s)]
                visual=bool(page.images or captions or len(page.curves)>5 or len(page.lines)>10)
                scanned=len(norm(raw))<45
                labels=""
                if ocr and (scanned or visual):
                    try:
                        words,grids=ocr_layout(path,n)
                        if scanned:
                            raw=words or raw
                            if not words: issues.append(f"Page {n+1} — OCR found no text")
                        else:
                            existing=norm(raw)
                            labels="\n".join(t for t in words.splitlines() if norm(t) and norm(t) not in existing)
                        if not any(tables): tables=grids
                    except Exception as err: issues.append(f"Page {n+1} — OCR failed ({err})")
                f.write((raw or "_No readable text extracted._")+"\n\n")
                searchable.append(raw+" "+labels)
                for j,table in enumerate(filter(None,tables),1):
                    f.write(f"### Extracted table {n+1}.{j}\n\n{table}\n\n")
                if captions: f.write("### Captions\n\n"+"\n\n".join(captions)+"\n\n")
                if labels: f.write("### Additional OCR text and figure labels\n\n"+labels+"\n\n")
                if images and (scanned or visual):
                    folder=dest/key
                    folder.mkdir(exist_ok=True)
                    pic,_=render_page(path,n,1350)
                    target=folder/f"page-{n+1}.png"
                    pic.save(target)
                    f.write(f"![Page {n+1} for visual verification]({key}/{target.name})\n\n")
            except Exception as err:
                issues.append(f"Page {n+1} — {err}")
                f.write("_Page extraction incomplete. Check the original PDF._\n\n")
            finally: page.close()
    r["SearchText"]=" ".join(" ".join(searchable).split())[:500000]
    return out,issues

def bundle(folder,records,mode,ocr=True,images=True):
    dest=Path(tempfile.mkdtemp(prefix="PaperShelf "+mode+" "+datetime.now().strftime("%Y-%m-%d " ),dir=folder))
    if mode=="Citations":
        count=citation_files(dest,records)
        return f"Saved {count} references in four styles and CSL JSON. Skipped {len(records)-count} without titles.\n{dest}"
    index=["# PaperShelf library","", "Extracted text, OCR and table boundaries may contain errors. Check the original before using numerical values.",""]
    warnings=[]
    done=0
    for i,r in enumerate(records,1):
        events.put(("progress",f"Markdown {i} of {len(records)}   /   {Path(r['Location']).name}"))
        try:
            file,notes=markdown_pdf(dest,r,i,ocr,images)
            index.append(f"- [{r['Title'] or file.stem}]({file.name})")
            warnings.extend(file.name+" — "+s for s in notes)
            done+=1
        except Exception as err: warnings.append(Path(r["Location"]).name+" — "+str(err))
    if warnings: index.extend(["","## Extraction warnings","",*warnings])
    (dest/"Index.md").write_text("\n".join(index),encoding="utf8")
    return f"Saved {done} of {len(records)} papers. {len(warnings)} warnings in Index.md.\n{dest}"


def csl(r,key):
    x={"id":str(key),"type":r["Type"] or "article-journal","title":r["Title"],"author":[]}
    for p in r["Authors"].split(";"):
        if not p.strip(): continue
        fam,sep,given=p.strip().partition(",")
        x["author"].append({"family":fam.strip(),"given":given.strip()} if sep else {"literal":fam})
    if re.fullmatch(r"\d{4}",r["Year"]): x["issued"]={"date-parts":[[int(r["Year"])]]}
    for k,v in zip(fields[3:9],["DOI","container-title","volume","issue","page","publisher"]):
        if r[k] and not (k=="DOI" and r.get("Unverified")): x[v]=r[k]
    if r.get("Standard"):
        x["number"]=r["Standard"]
        if r["Authors"] in orgs.values(): x["author"]=[{"literal":r["Authors"]}]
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
    if r.get("Standard"):
        s=r["Title"] if standard(r["Title"])[0] else r["Standard"]+(" - "+r["Title"] if r["Title"] else "")
    s=re.sub(r'[<>:"/\\|?*\x00-\x1f]'," ",s)
    s=" ".join(s.split()).strip(". ") or "Paper"
    m=re.search(r"(?i)(?:^|[\s_-])(L\d{2,})$",Path(r["Source"]).stem)
    if len(s)>155:
        s=s[:156].rsplit(" ",1)[0].rstrip(" .-") if " " in s[:156] else "Paper"
    return s.rstrip(". ")+(" - "+m[1] if keep and m else "")+".pdf"
def save_pdf(r,folder,move):
    src=Path(r["Location"])
    if move and os.name!="nt": raise RuntimeError("Rename requires Windows")
    if not unchanged(src,r["Digest"]): raise ValueError("PDF changed. Rescan before processing.")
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
    stem=datetime.now().strftime("PaperShelf Catalogue %Y-%m-%d %H-%M-%S")
    for num in range(1,10000):
        dest=Path(folder)/(stem if num==1 else f"{stem} ({num})")
        try:
            dest.mkdir()
            break
        except FileExistsError: continue
    else: raise IOError("Choose a new catalogue location")
    wb=Workbook()
    sheet=wb.active
    sheet.title="Papers"
    duplicates(rows)
    def safe(x):
        return "'"+x if isinstance(x,str) and x.lstrip().startswith(("=","+","-","@")) else x
    with (dest/"Catalogue.csv").open("w",newline="",encoding="utf-8-sig") as f:
        w=csv.writer(f)
        cols=["Title","Authors","Year","Journal","DOI","Status","Duplicate","Location","Source","Proposed","Volume","Issue","Pages","Publisher","Type","Detected","OCR","Provider","Notes","Standard"]
        w.writerow(cols+list(styles))
        sheet.append(cols+list(styles))
        for n,r in enumerate(rows,2):
            values=[r.get(c,"") for c in cols]+[cite(r,s) for s in styles]
            w.writerow([safe(v) for v in values])
            for j,v in enumerate(values,1):
                cell=sheet.cell(n,j,re.sub(r"[\000-\010\013-\014\016-\037]","",v))
                cell.data_type="s"
                cell.alignment=Alignment(vertical="top",wrap_text=True)
                if n%2==0: cell.fill=PatternFill("solid",fgColor="EDF6F6")
                if j==8 or (j==5 and doi(v)==v and v and not r.get("Unverified")):
                    cell.hyperlink=Path(v).absolute().as_uri() if j==8 else "https://doi.org/"+quote(v,safe="/")
                    cell.font=Font(color="006C79",underline="single")
            sheet.row_dimensions[n].height=80
    for i,c in enumerate(sheet[1],1):
        c.fill=PatternFill("solid",fgColor="143949")
        c.font=Font(color="FFFFFF",bold=True)
        sheet.column_dimensions[get_column_letter(i)].width=[52,38,11,34,30,22,24,55,50,50,12,12,16,25,22,32,20,25,42,27,68,68,68,68][i-1]
    sheet.row_dimensions[1].height=24
    sheet.freeze_panes="B2"
    sheet.auto_filter.ref=sheet.dimensions
    wb.save(dest/"Catalogue.xlsx")
    records=[csl(r,i+1) for i,r in enumerate(rows) if r["Title"]]
    (dest/"Zotero.json").write_text(json.dumps(records,ensure_ascii=False,indent=2),encoding="utf-8")
    return dest


import sqlite3
from contextlib import closing
pdf_guard=threading.Lock()

def search_db(path):
    path.parent.mkdir(parents=True,exist_ok=True)
    con=sqlite3.connect(path,timeout=20)
    con.execute("PRAGMA journal_mode=WAL")
    con.executescript("""
        CREATE TABLE IF NOT EXISTS pages (
          digest TEXT, page INTEGER, status TEXT, PRIMARY KEY(digest,page));
        CREATE TABLE IF NOT EXISTS docs (digest TEXT PRIMARY KEY, total INTEGER);
        CREATE VIRTUAL TABLE IF NOT EXISTS passages USING fts5(
          digest UNINDEXED, page UNINDEXED, pos UNINDEXED, source UNINDEXED,
          body, tokenize='unicode61 remove_diacritics 2');
    """)
    return con

def tidy_para(raw):
    raw=unicodedata.normalize("NFKC",raw.replace("\u00ad",""))
    raw=re.sub(r"(?<=[a-z])-\s*\n\s*(?=[a-z])",lambda m:"- " if raw[max(0,m.start()-5):m.start()].lower()=="shear" else "",raw)
    return " ".join(raw.replace("\x00"," ").split())

def page_content(page,path,n,force=False):
    from pdfminer.layout import LTTextBox, LTFigure
    def boxes(node):
        for obj in node:
            if isinstance(obj,LTTextBox): yield obj.get_text()
            elif isinstance(obj,LTFigure): yield from boxes(obj)
    records=[]
    native=""
    error=""
    try:
        for raw in boxes(page.layout):
            para=tidy_para(raw)
            if para: records.append(("Text",para))
        if not records:
            raw=page.extract_text() or ""
            for part in re.split(r"\n\s*\n",raw):
                if part.strip(): records.append(("Text",tidy_para(part)))
        native=" ".join(t for _,t in records)
        area=sum(i["width"]*i["height"] for i in page.images)
        image_page=area>.45*page.width*page.height
    except Exception as exc:
        error=str(exc)[:160]
        image_page=True
    if force or image_page or len(norm(native))<65 or native.count("(cid:")>3:
        try:
            lines,conf=ocr_page(path,n,paragraphs=True)
            seen=norm(native)
            for raw,_,_ in lines:
                para=tidy_para(raw)
                if norm(para) and norm(para) not in seen:
                    records.append(("OCR "+str(conf)+"%",para))
            if lines: error=""
        except Exception as exc: error="OCR: "+str(exc)[:160]
    return records,error or ("OK" if records else "No readable text")

def index_papers(dbpath,library,stop,notify,force=False):
    import pdfplumber
    mapped={}
    warnings=[]
    done=0
    with closing(search_db(dbpath)) as con:
        for i,r in enumerate(library):
            if stop.is_set(): break
            path=Path(r["Location"])
            try:
                stat=path.stat()
                stamp=(stat.st_size,stat.st_mtime_ns)
                key=f"{i+1}/{len(library)}   {path.name[:62]}"
                notify("Checking "+key)
                with path.open("rb") as stream:
                    digest=hashlib.file_digest(stream,"sha256").hexdigest()
                if digest in mapped:
                    mapped[digest].append(i)
                    notify((digest,i))
                    continue
                ready=dict(con.execute("SELECT page,status FROM pages WHERE digest=?",(digest,)))
                doc=con.execute("SELECT total FROM docs WHERE digest=?",(digest,)).fetchone()
                if force:
                    with con:
                        con.execute("DELETE FROM passages WHERE digest=?",(digest,))
                        con.execute("DELETE FROM pages WHERE digest=?",(digest,))
                    ready={}
                if not doc or len(ready)!=doc[0] or any(s not in ("OK","No readable text") for s in ready.values()):
                    with pdfplumber.open(path,laparams={"line_margin":.45,"boxes_flow":None}) as book:
                        total=len(book.pages)
                        with pdf_guard:
                            import pypdfium2 as pdfium
                            with pdfium.PdfDocument(str(path)) as check:
                                if len(check)!=total:
                                    raise ValueError("PDF readers disagree on page count. Check the original PDF.")
                        with con: con.execute("INSERT OR REPLACE INTO docs VALUES(?,?)",(digest,total))
                        for j,page in enumerate(book.pages,1):
                            if stop.is_set(): break
                            if ready.get(j) in ("OK","No readable text"): continue
                            notify(f"{key}   ·   PDF page {j}/{total}")
                            try:
                                passages,status=page_content(page,path,j-1,force)
                            except Exception as exc:
                                passages,status=[],str(exc)[:160]
                            finally: page.close()
                            with con:
                                if j in ready:
                                    con.execute("DELETE FROM passages WHERE digest=? AND page=?",(digest,j))
                                con.executemany("INSERT INTO passages VALUES(?,?,?,?,?)",
                                    [(digest,j,k,kind,body) for k,(kind,body) in enumerate(passages,1)])
                                con.execute("INSERT OR REPLACE INTO pages VALUES(?,?,?)",(digest,j,status))
                            ready[j]=status
                stat=path.stat()
                if stamp!=(stat.st_size,stat.st_mtime_ns): raise IOError("Changed during indexing. Refresh to try again.")
                mapped[digest]=[i]
                notify((digest,i))
                done+=len(ready)
                warnings.extend(f"{path.name} · p. {j} · {s}" for j,s in ready.items() if s!="OK")
                if digest!=r.get("Digest"): warnings.append(path.name+" · PDF changed since library import. Check metadata.")
            except Exception as exc: warnings.append(f"{path.name} · {exc}")
        if not stop.is_set():
            for (old,) in con.execute("SELECT digest FROM docs").fetchall():
                if old not in mapped and not warnings:
                    with con:
                        for table in ("passages","pages","docs"):
                            con.execute("DELETE FROM "+table+" WHERE digest=?",(old,))
    return mapped,done,warnings

def query_phrases(query):
    terms=[]
    for part in re.split(r"(?i)\s+OR\s+|,",query[:400]):
        words=re.findall(r"[^\W_]+",part.lower())
        if not words: continue
        phrase=" ".join(words)
        aliases={"shear wall":["shear wall","shear walls","shearwall","shearwalls"],
                 "fvd":["fvd","fvds","f v d","fluid viscous damper","fluid viscous dampers"]}
        terms.extend(next((items for items in aliases.values() if phrase in items),[phrase]))
    return " OR ".join('"'+s+'"' for s in dict.fromkeys(terms))

def search_passages(path,mapping,query):
    expr=query_phrases(query)
    if not expr: return []
    results=[]
    with closing(search_db(path)) as con:
        for digest,pg,pos,kind,marked in con.execute(
            "SELECT digest,page,pos,source,highlight(passages,4,char(1),char(2)) FROM passages WHERE passages MATCH ?",(expr,)):
            for i in mapping.get(digest,[]):
                results.append((i,int(pg),int(pos),kind,marked))
    return sorted(results)

def raw_para(marked):
    return marked.replace("\x01","").replace("\x02","")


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
        renamed=save_pdf(sample,d,True) if os.name=="nt" else src.rename(d/"moved.pdf")
        assert renamed.is_file() and not src.exists() and renamed not in (copy1,copy2)
        sample.update(Location=str(renamed))
        cat=catalogue([sample],d)
        assert json.loads((cat/"Zotero.json").read_text(encoding="utf-8"))[0]["title"]=="Sample paper"
        assert str(renamed) in (cat/"Catalogue.csv").read_text(encoding="utf-8-sig")
        from PIL import Image, ImageDraw, ImageFont
        im=Image.new("RGB",(1800,2400),"white")
        pen=ImageDraw.Draw(im)
        face=str(Path(os.environ["WINDIR"])/"Fonts"/"arial.ttf") if os.name=="nt" else "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"
        for y,size,line in [(170,70,"Research Methods for Structural Safety"),(345,48,"Alice Brown and David Smith"),(490,44,"Published in 2022"),(600,44,"DOI: 10.1234/test.2022")]:
            pen.text((100,y),line,font=ImageFont.truetype(face,size),fill="black")
        scanned=d/"scan.pdf"
        im.save(scanned,resolution=220,quality=95)
        assert not PdfReader(str(scanned)).pages[0].extract_text().strip()
        before=scanned.read_bytes()
        result=scan(scanned,False)
        if not getattr(sys,"frozen",False): print("OCR",result)
        assert result["Title"]=="Research Methods for Structural Safety" and "Brown" in result["Authors"] and "Smith" in result["Authors"],result
        assert result["Year"]=="2022" and result["DOI"]=="10.1234/test.2022" and not result["Use"], result
        assert scanned.read_bytes()==before and not scan(scanned,False,False).get("OCR")
        book=load_workbook(cat/"Catalogue.xlsx")
        assert book.active["H2"].hyperlink and book.active.auto_filter.ref
        assert candidates("10.1002/eqe.\n1234")==["10.1002/eqe.1234"]
        pair=[sample.copy(),sample.copy()]
        duplicates(pair)
        assert pair[1]["Duplicate"] and not pair[1]["Use"]
        real_api=crossref
        def fixture(url):
            if not url.startswith("?"): raise ValueError("partial DOI")
            return {"items":[{"title":["A synthetic title for a research paper about testing software"],"DOI":"10.1002/eqe.1234","author":[{"family":"Doe"},{"family":"Roy"}],"container-title":["Example Journal"],"issued":{"date-parts":[[2020]]},"page":"23-45","volume":"7","issue":"1"}]}
        crossref=fixture
        matched={"Title":fixture("?")["items"][0]["title"][0],"Year":"","Authors":""}
        identify(matched,matched["Title"],["10.1002/eqe"])
        assert matched["Use"] and matched["DOI"].endswith(".1234") and matched["Authors"]=="Doe; Roy"
        crossref=real_api
        assert not plausible("f93m49.fm") and not plausible("World Conference on Earthquake Engineering")
        assert not author_ok("TESTER") and not author_ok("CRB")
        assert file_hints(Path("2014-structural-analysis-of-columns - L012.pdf"))==("structural analysis of columns","2014")
        longname=filename(dict(demo,Title="Engineering "*35),"Author - Year - Title",True)
        assert longname.endswith("Engineering - L001.pdf"), longname
        img,total=render_page(scanned,0,350)
        assert total==1 and img.width>=349
        batch=[[str(src),str(renamed),sample["Digest"]]]
        saved=d/"state.json"
        write_state(saved,[sample],[batch])
        data,undo_stack=read_state(saved)
        src.write_bytes(b"occupied")
        assert restore_batch(data,undo_stack[0]) and src.read_bytes()==b"occupied"
        src.unlink()
        assert not restore_batch(data,undo_stack[0]) and data[0]["Location"]==str(src)
        sample["Location"]=str(src)
        saved_provider=external_records
        def fake(source,title):
            if source=="OpenAlex": raise OSError("Unavailable")
            yield dict(demo,Title=title,DOI="10.1234/test")
        external_records=fake
        probe=dict(demo,Title="Testing a secondary bibliographic lookup",Status="Review")
        fallback(probe,[probe["Title"]],["10.1234/test"],"")
        assert probe["Provider"]=="Semantic Scholar" and probe["Use"]
        external_records=saved_provider

        for s,code in [("Nepal National Building Code NBC 105:2020","NBC 105:2020"),("IS 1893 (Part 1):2016","IS 1893 (Part 1):2016"),("ACI 318-19","ACI 318-19"),("ASTM C39/C39M-21","ASTM C39/C39M-21"),("ASCE/SEI 7-22","ASCE 7-22")]:
            assert standard(s)[0]==code,(s,standard(s))
        paper=dict(sample,Authors="Kolozvari, Krisztian",Title="Shear-wall tests with fluid viscous dampers")
        assert library_search(paper,"kolozvari","Author") and library_search(paper,"shear wall","Topic") and library_search(paper,"FVD","Topic")
        assert not library_search(paper,"damper","Author")
        legacy=d/"legacy.xlsx"
        wb=Workbook()
        ws=wb.active
        ws.title="Papers"
        ws.append(["Title","Authors","Year","Journal","DOI","Status","Duplicate","Location","Source","Proposed","Volume","Issue","Pages","Publisher","Type","Detected","OCR"])
        ws.append(["Shear wall","Smith, Alice",2020,"","","Renamed","",str(scanned),str(d/"prior.pdf"),scanned.name])
        ws.append(["Copy","A",2020,"","","Copied","",str(src),str(d/"other.pdf"),src.name])
        wb.save(legacy)
        items,errors=load_catalogue(legacy,[])
        assert len(items)==2 and not errors and scanned.exists(),errors
        batch,blocked=legacy_rows(items)
        assert len(batch)==1 and not blocked
        assert not restore_batch(items,batch) and (d/"prior.pdf").exists()
        assert not restore_batch(items,[[str(scanned),str(d/"prior.pdf"),items[0]["Digest"]]])
        assert citation_files(d,[paper,demo])==2 and "[2]" in (d/"IEEE.txt").read_text(encoding="utf8")
        file,errors=markdown_pdf(d,items[0],1)
        assert not errors and "Structural Safety" in file.read_text(encoding="utf8"),errors
        assert "| --- | --- |" in md_grid([["A","B"],["1","2"]])

        import sqlite3
        from pypdf.generic import DictionaryObject,NameObject,DecodedStreamObject
        trial=d/"searchable.pdf"
        testdoc=PdfWriter()
        testdoc.add_blank_page(600,800)
        tp=testdoc.add_blank_page(600,800)
        def obj(**kw):
            return DictionaryObject({NameObject("/"+k):v for k,v in kw.items()})
        font=obj(Type=NameObject("/Font"),Subtype=NameObject("/Type1"),BaseFont=NameObject("/Helvetica"))
        tp[NameObject("/Resources")]=obj(Font=obj(F1=font))
        stream=DecodedStreamObject()
        stream.set_data(b"BT /F1 14 Tf 50 700 Td (The shear-wall system reduced drift during shaking.) Tj 0 -18 Td (Fluid viscous dampers limited the displacement.) Tj ET")
        tp[NameObject("/Contents")]=testdoc._add_object(stream)
        testdoc.write(str(trial))
        raster=d/"images.pdf"
        pic=Image.new("RGB",(1600,1600),"white")
        paint=ImageDraw.Draw(pic)
        for y,content in [(130,"The shear wall limited lateral drift."),(220,"The FVD reduced seismic forces.")]:
            paint.text((80,y),content,font=ImageFont.truetype(face,66),fill="black")
        im.save(raster,save_all=True,append_images=[im,pic],resolution=220,quality=96)
        records=[{"Location":str(p),"Digest":hashlib.sha256(p.read_bytes()).hexdigest()} for p in [trial,raster]]
        dbfile=d/"test.sqlite"
        interrupted=threading.Event()
        def interrupt_at_first_page(value):
            if "PDF page 1/" in str(value): interrupted.set()
        partial,num,_=index_papers(dbfile,records,interrupted,interrupt_at_first_page)
        assert num==1 and interrupted.is_set()
        mapping,num,warnings=index_papers(dbfile,records,threading.Event(),lambda _:None)
        assert num==5,(num,warnings)
        for phrase in ("shear wall","FVD","shear wall OR FVD"):
            matches=search_passages(dbfile,mapping,phrase)
            assert {(i,number) for i,number,*_ in matches}=={(0,2),(1,3)},(phrase,matches,warnings)
            assert all("\x01" in t[-1] for t in matches)
            assert any(t[3].startswith("OCR") for t in matches)
        assert not search_passages(dbfile,mapping,"not mentioned anywhere")
        progress_log=[]
        index_papers(dbfile,records,threading.Event(),progress_log.append)
        assert not any("PDF page" in str(x) for x in progress_log)


    checks=[s+": "+cite(demo,s) for s in styles]
    assert all("sample paper" in x.lower() for x in checks),checks

if sys.platform=="win32":
    import ctypes
    try: ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception: pass
root=tk.Tk()
scale=max(1,root.winfo_fpixels("1i")/96)
def px(n): return round(n*scale)
root.title("PaperShelf   /   Research library")
root.geometry(f"{min(px(1220),root.winfo_screenwidth()-40)}x{min(px(790),root.winfo_screenheight()-90)}")
root.minsize(780,520)
root.configure(bg="#f3f6f9")
style=ttk.Style()
style.theme_use("clam")
style.configure(".",background="#f3f6f9",foreground="#173347",font=("Segoe UI",10))
style.configure("Treeview",background="white",fieldbackground="white",rowheight=px(35),borderwidth=0)
style.configure("Treeview.Heading",font=("Segoe UI",10,"bold"),padding=6)
style.configure("TButton",padding=(10,7),borderwidth=0,background="#dce6ed")
style.configure("Primary.TButton",background="#14665d",foreground="white")
style.map("Primary.TButton",background=[("active","#104e48")])
style.map("Treeview",background=[("selected","#155865")])
rows=[]
events=queue.Queue()
busy=False
ocr_enabled=tk.BooleanVar(value=True)
online=tk.BooleanVar(value=True)
keep=tk.BooleanVar(value=True)
pattern=tk.StringVar(value="Author - Year - Title")
fmt=tk.StringVar(value="APA")
status=tk.StringVar(value="Add one PDF, several PDFs or a folder. Only matched papers are checked automatically.")

view=tk.StringVar(value="All papers")
history=[]
state_path=Path(os.getenv("LOCALAPPDATA") or Path.home())/"PaperShelf"/"library-v3.json"
def persist():
    if "--check" in sys.argv: return
    try: write_state(state_path,rows,history)
    except Exception as e: mb.showerror("Unable to save library",str(e))
def close_app():
    if busy: return mb.showinfo("PaperShelf","Wait for processing to finish.")
    persist()
    root.destroy()
def visible(r):
    if not library_search(r,search.get(),search_scope.get()): return False
    return {"All papers":True,"Standards":bool(r.get("Standard")),"Imported":bool(r.get("Imported")),"Checked":r["Use"],"Needs review":needs_review(r),
            "Duplicates":bool(r.get("Duplicate")),"Matched":bool(r.get("Provider")),
            "Processed":r["Status"] in ("Renamed","Copied"),"OCR":bool(r.get("OCR"))}[view.get()]
def filter_rows(*_):
    if busy: return
    old=current()
    for i,r in enumerate(rows):
        if visible(r): tree.move(str(i),"","end")
        else: tree.detach(str(i))
    ids=tree.get_children()
    if ids:
        key=str(old) if str(old) in ids else ids[0]
        tree.selection_set(key)
        tree.see(key)
    else:
        tree.selection_remove(*tree.selection())
        preview.configure(state="normal")
        preview.delete("1.0","end")
        preview.configure(state="disabled")
        citation.delete("1.0","end")
    status.set(f"{len(ids)} shown. File actions include all checked rows across filters.")
def retry():
    pending=[(i,r.copy()) for i,r in enumerate(rows) if needs_review(r)]
    if not pending: return mb.showinfo("Retry","No unresolved papers.")
    use,ocr=online.get(),ocr_enabled.get()
    def work():
        crossref.cache_clear()
        for number,(i,old) in enumerate(pending,1):
            events.put(("progress",f"Retrying {number} of {len(pending)}"))
            new=scan(Path(old["Location"]),use,ocr)
            if new.get("Digest") and (new.get("Use") or not old.get("Provider")):
                new["Source"]=old["Source"]
                events.put(("replace",(i,new)))
        return f"Retried {len(pending)} papers. Check Needs review for unresolved items."
    task(work)
def undo():
    if not history: return mb.showinfo("Undo","No PaperShelf 3 renames to undo.")
    batch=history[-1]
    if not mb.askyesno("Restore filenames",f"Restore {len(batch)} filenames from the last rename? Changed files and occupied names will be skipped.\n\n"+"\n".join(Path(x[0]).name for x in batch[:4])): return
    def work():
        errors=restore_batch(rows,batch)
        if not batch: history.pop()
        if errors: raise RuntimeError("Skipped files remain available for retry.\n"+"\n".join(errors[:8]))
        return "Original filenames restored. Export a fresh catalogue for updated paths."
    task(work)
def show_pdf(index=None,start_page=0):
    from PIL import ImageTk
    i=current() if index is None else index
    if i is None or busy: return
    path=Path(rows[i]["Location"])
    parent=root.grab_current() or root
    win=tk.Toplevel(parent)
    def dismiss(*_):
        win.destroy()
        if parent!=root: parent.grab_set()
    win.protocol("WM_DELETE_WINDOW",dismiss)
    win.title("Preview  /  "+path.name)
    win.geometry(f"{min(px(830),root.winfo_screenwidth()-60)}x{min(px(850),root.winfo_screenheight()-100)}")
    win.transient(root)
    win.grab_set()
    top=ttk.Frame(win)
    top.pack(fill="x",pady=6)
    info=tk.StringVar()
    canvas=tk.Canvas(win,bg="#344755",highlightthickness=0)
    for orient,side,axis in [("vertical","right","y"),("horizontal","bottom","x")]:
        scroll=ttk.Scrollbar(win,orient=orient,command=getattr(canvas,axis+"view"))
        scroll.pack(side=side,fill=axis)
        canvas.configure(**{axis+"scrollcommand":scroll.set})
    canvas.pack(fill="both",expand=True)
    n,total,zoom=start_page,start_page+1,1
    def draw(delta=0,factor=1):
        nonlocal n,total,zoom
        n=max(0,min(n+delta,total-1))
        zoom=max(.45,min(3,zoom*factor))
        try:
            pic,total=render_page(path,n,max(350,canvas.winfo_width()-10)*zoom)
            canvas.photo=ImageTk.PhotoImage(pic)
            canvas.delete("all")
            canvas.create_image(5,5,image=canvas.photo,anchor="nw")
            canvas.configure(scrollregion=(0,0,pic.width+10,pic.height+10))
            canvas.yview_moveto(0)
            info.set(f"Page {n+1} of {total}    {zoom:.0%}")
        except Exception as e: info.set(str(e)[:80])
    for label,fn in [("Previous",lambda:draw(-1)),("Next",lambda:draw(1)),("−",lambda:draw(0,.8)),("+",lambda:draw(0,1.25))]:
        button(top,label,fn)
    ttk.Label(top,textvariable=info).pack(side="left",padx=10)
    win.bind("<MouseWheel>",lambda e:canvas.yview_scroll(-int(e.delta/120),"units"))
    win.bind("<Escape>",dismiss)
    win.update_idletasks()
    draw()
def review_duplicates():
    duplicates(rows)
    pairs=[(int(r["Duplicate"].split("#")[1])-1,i) for i,r in enumerate(rows) if r.get("Duplicate")]
    if not pairs: return mb.showinfo("Duplicates","No duplicate records found.")
    win=tk.Toplevel(root)
    win.title("Review duplicates")
    win.transient(root)
    win.grab_set()
    ttk.Label(win,text="Compare files and choose which to include. Both files stay on disk.",padding=12).pack()
    listing=tk.Listbox(win,width=95,height=8,exportselection=False,font=("Segoe UI",10))
    listing.pack(fill="both",expand=True,padx=12)
    for a,b in pairs: listing.insert("end",f"  #{b+1}    {rows[b]['Duplicate']}    /    {Path(rows[b]['Location']).name}")
    details=tk.Text(win,height=10,width=90,wrap="word",font=("Segoe UI",10),padx=10,pady=6)
    details.pack(fill="both",expand=True,padx=12,pady=8)
    def pair(): return pairs[(listing.curselection() or [0])[0]]
    def compare(*_):
        details.configure(state="normal")
        details.delete("1.0","end")
        for i in pair():
            r=rows[i]
            details.insert("end",f"#{i+1}   {'Checked' if r['Use'] else 'Excluded'}   {r['Title']}\n{r['Location']}\n{r['DOI']}   {r['Status']}\n\n")
        details.configure(state="disabled")
    def choose(side):
        a,b=pair()
        for x,y in pairs:
            if x==a: rows[y]["Use"]=False
        rows[a]["Use"]=side==0
        rows[b]["Use"]=side==1
        redraw()
        compare()
        persist()
    tools=ttk.Frame(win)
    tools.pack(pady=8)
    for name,cmd in [("View first",lambda:show_pdf(pair()[0])),("View second",lambda:show_pdf(pair()[1])),("Use first",lambda:choose(0)),("Use second",lambda:choose(1)),("Exclude group",lambda:choose(-1))]:
        button(tools,name,cmd)
    listing.bind("<<ListboxSelect>>",compare)
    listing.selection_set(0)
    compare()



def import_xlsx():
    name=fd.askopenfilename(title="Import a trusted PaperShelf catalogue",filetypes=[("Excel catalogue","*.xlsx")])
    if not name: return
    view.set("All papers")
    search.set("")
    def work():
        items,errors=load_catalogue(name,rows)
        for row in items: events.put(("row",row))
        return (f"Imported {len(items)} new records. Existing paths were merged or skipped. "
                f"{sum(r['Status']=='Missing file' for r in items)} missing PDFs. {len(errors)} invalid rows.\n"
                "No files renamed. Use Restore 2.1 to review original names.\n"+"\n".join(errors[:4]))
    task(work)

def restore_old():
    batch,skips=legacy_rows(rows)
    if not batch: return mb.showinfo("Restore 2.1",f"No eligible imported renames. {len(skips)} conflicts or missing files.")
    win=tk.Toplevel(root)
    win.title("Restore original PDF names")
    win.transient(root)
    win.grab_set()
    ttk.Label(win,text=f"{len(batch)} eligible   /   {len(skips)} unavailable. Select files below. Ctrl or Shift selects multiple rows.",padding=10).pack()
    ttk.Label(win,text="Version 2.1 did not record file fingerprints. Verify these paths. Changes after import will be skipped.").pack()
    box=ttk.Frame(win)
    box.pack(fill="both",expand=True,padx=10,pady=10)
    listing=tk.Listbox(box,width=110,height=13,selectmode="extended",exportselection=False,font=("Segoe UI",10))
    for direction,side,axis in [("horizontal","bottom","x"),("vertical","right","y")]:
        scroll=ttk.Scrollbar(box,orient=direction,command=getattr(listing,axis+"view"))
        scroll.pack(side=side,fill=axis)
        listing.configure(**{axis+"scrollcommand":scroll.set})
    listing.pack(fill="both",expand=True)
    for before,after,_ in batch: listing.insert("end",f"{Path(after).name}    →    {Path(before).name}     |     {Path(after).parent}")
    def restore():
        selected=[batch[i] for i in listing.curselection()]
        if not selected: return mb.showinfo("Restore","Select at least one row.",parent=win)
        if not mb.askyesno("Restore",f"Restore {len(selected)} filenames in place? Confirm the displayed names are correct.",parent=win): return
        win.destroy()
        def work():
            remaining=selected.copy()
            failures=restore_batch(rows,remaining)
            reverse=[[after,before,digest] for before,after,digest in selected if [before,after,digest] not in remaining]
            if reverse: history.append(reverse)
            return f"Restored {len(reverse)} filenames. Skipped {len(failures)}. Undo rename reverses this restore.\n"+"\n".join(failures[:4])
        task(work)
    controls=ttk.Frame(win)
    controls.pack(pady=8)
    button(controls,"Select all eligible",lambda:listing.selection_set(0,"end"))
    button(controls,"Restore selected",restore,True)
    button(controls,"Cancel",win.destroy)

def export_dialog():
    win=tk.Toplevel(root)
    win.title("Bulk export")
    win.transient(root)
    win.grab_set()
    sets={"Search results":[r for r in rows if visible(r)],"Checked":[r for r in rows if r["Use"]],"Entire library":rows}
    scope=tk.StringVar(value="Search results")
    images=tk.BooleanVar(value=True)
    recognize=tk.BooleanVar(value=ocr_enabled.get())
    for s,group in sets.items():
        ttk.Radiobutton(win,variable=scope,value=s,text=f"{s}  ({len(group)})").pack(anchor="w",padx=16,pady=4)
    ttk.Separator(win).pack(fill="x",pady=5)
    ttk.Label(win,text="Citations include APA, IEEE, MLA, Vancouver and Zotero CSL JSON.").pack(padx=14)
    ttk.Label(win,text="Markdown reads all pages locally. Verify extracted tables and figure labels.",padding=8).pack()
    ttk.Checkbutton(win,text="OCR scanned pages and figures (slower)",variable=recognize).pack(anchor="w",padx=14)
    ttk.Checkbutton(win,text="Include page images for visual checks",variable=images).pack(anchor="w",padx=14)
    def run(mode):
        records=list(sets[scope.get()])
        if not records: return mb.showinfo("Export","No papers in this selection.",parent=win)
        d=fd.askdirectory(title="Save export in",parent=win)
        if not d: return
        ocr,pics=recognize.get(),images.get()
        win.destroy()
        task(lambda:bundle(d,records,mode,ocr,pics))
    controls=ttk.Frame(win)
    controls.pack(pady=14)
    button(controls,"Export citations",lambda:run("Citations"),True)
    button(controls,"Export Markdown",lambda:run("Markdown"),True)



def full_search(*_):
    if busy or root.grab_current(): return
    if not rows: return mb.showinfo("Full text","Add PDFs or import a catalogue first.")
    win=tk.Toplevel(root)
    win.title("PaperShelf   /   Search inside PDFs")
    win.geometry(f"{min(px(1140),root.winfo_screenwidth()-50)}x{min(px(760),root.winfo_screenheight()-85)}")
    win.minsize(730,500)
    win.transient(root)
    win.grab_set()
    dbpath=state_path.with_name("fulltext-v1.sqlite")
    messages=queue.Queue()
    stop=threading.Event()
    active=False
    closing_window=False
    mapping={}
    hits=[]
    notes=[]
    query=tk.StringVar(value=search.get())
    summary=tk.StringVar(value="Search every paper in the library, including unchecked rows.")
    progress=tk.StringVar()
    header=tk.Frame(win,bg="#103647")
    header.pack(fill="x")
    tk.Label(header,text="Search inside PDFs",font=("Segoe UI",16,"bold"),fg="white",bg="#103647").pack(side="left",padx=15,pady=10)
    tk.Label(header,text="LOCAL INDEX   /   ENGLISH OCR",fg="#9fded7",bg="#103647").pack(side="right",padx=15)
    def strip():
        line=ttk.Frame(win)
        line.pack(fill="x",padx=14,pady=5)
        return line
    toolbar=strip()
    entry=ttk.Entry(toolbar,textvariable=query,font=("Segoe UI",12))
    entry.pack(side="left",fill="x",expand=True,padx=4)
    entry.focus_set()
    entry.selection_range(0,"end")
    ttk.Label(strip(),text="Enter a phrase or separate alternatives with OR.   Example   shear wall OR FVD    •    FVD also finds fluid viscous damper.").pack(side="left")
    ttk.Label(strip(),textvariable=summary,font=("Segoe UI",10,"bold")).pack(side="left")
    foot=ttk.Frame(win)
    foot.pack(fill="x",side="bottom",padx=14,pady=8)
    ttk.Label(foot,textvariable=progress,anchor="w").pack(fill="x")
    actions=ttk.Frame(foot)
    actions.pack(fill="x",pady=4)
    pane=ttk.Panedwindow(win,orient="vertical")
    pane.pack(fill="both",expand=True,padx=14,pady=4)
    table=ttk.Frame(pane)
    below=ttk.Frame(pane)
    pane.add(table,weight=3)
    pane.add(below,weight=2)
    result=ttk.Treeview(table,columns=("Paper","PDF page","Source","Matching text"),show="headings",selectmode="browse",height=8)
    for c,w in zip(result["columns"],(350,86,92,490)):
        result.heading(c,text=c)
        result.column(c,width=px(w),minwidth=60,stretch=w>100)
    y=ttk.Scrollbar(table,command=result.yview)
    y.pack(side="right",fill="y")
    result.configure(yscrollcommand=y.set)
    result.pack(fill="both",expand=True)
    detail_header=tk.StringVar()
    ttk.Label(below,textvariable=detail_header,font=("Segoe UI",10,"bold"),anchor="w").pack(fill="x",pady=5)
    buttons=ttk.Frame(below)
    buttons.pack(side="bottom",fill="x",pady=5)
    paragraph=tk.Text(below,height=6,font=("Segoe UI",11),wrap="word",relief="flat",padx=12,pady=8,state="disabled")
    paragraph.tag_configure("match",background="#ffe190",foreground="#152e40")
    scroll=ttk.Scrollbar(below,command=paragraph.yview)
    scroll.pack(side="right",fill="y")
    paragraph.configure(yscrollcommand=scroll.set)
    paragraph.pack(fill="both",expand=True)
    def selected():
        ids=result.selection()
        if ids and int(ids[0])<len(hits): return hits[int(ids[0])]
    def display(*_):
        item=selected()
        paragraph.configure(state="normal")
        paragraph.delete("1.0","end")
        detail_header.set("")
        if item:
            i,pg,pos,kind,marked=item
            detail_header.set(f"PDF page {pg}   ·   {kind}   ·   {Path(rows[i]['Location']).name}")
            for section in marked.split("\x01"):
                if "\x02" in section:
                    match,rest=section.split("\x02",1)
                    paragraph.insert("end",match,"match")
                    paragraph.insert("end",rest,())
                else: paragraph.insert("end",section,())
            ranges=paragraph.tag_ranges("match")
            if ranges: paragraph.see(ranges[0])
        paragraph.configure(state="disabled")
    def open_page(*_):
        item=selected()
        if item: show_pdf(item[0],item[1]-1)
    def copy_hit():
        item=selected()
        if item:
            i,pg,pos,kind,marked=item
            win.clipboard_clear()
            win.clipboard_append(f"{rows[i]['Title']}\n{Path(rows[i]['Location']).name} · PDF page {pg} · {kind}\n\n"+raw_para(marked))
    def search_now(*_):
        nonlocal hits
        if not win.winfo_exists(): return
        result.delete(*result.get_children())
        hits=[]
        if mapping and query.get().strip():
            try: hits=search_passages(dbpath,mapping,query.get())
            except Exception as exc: summary.set(str(exc)); display(); return
        for k,(i,pg,pos,kind,marked) in enumerate(hits):
            start=max(0,marked.find("\x01")-40)
            fragment=("…" if start else "")+raw_para(marked[start:])[:170]
            result.insert("","end",iid=str(k),values=(rows[i]["Title"] or Path(rows[i]["Location"]).name,pg,kind,fragment))
        count=len({h[0] for h in hits})
        summary.set((f"{len(hits)} passage{'s' if len(hits)!=1 else ''} in {count} paper{'s' if count!=1 else ''}" if query.get().strip() else "Type a phrase and press Enter")+
                    ("    •    Partial results while indexing" if active else ""))
        if hits:
            result.selection_set("0")
            result.focus("0")
        display()
    def details():
        if not notes: return mb.showinfo("Index report","No unreadable pages or file errors recorded.",parent=win)
        mb.showinfo("Index report","\n".join(notes[:15])+(f"\n… and {len(notes)-15} more." if len(notes)>15 else ""),parent=win)
    def cancel():
        if active:
            stop.set()
            progress.set("Stopping after this page…")
    def close():
        nonlocal closing_window
        if active:
            closing_window=True
            cancel()
        else: win.destroy()
    def launch(force=False):
        nonlocal active,mapping
        if active: return
        if force and not mb.askyesno("Rebuild index","Run OCR on every page, including pages with selectable text? This may take a long time.",parent=win): return
        mapping={}
        active=True
        stop.clear()
        notes.clear()
        search_now()
        def work():
            try:
                data=index_papers(dbpath,rows,stop,lambda v:messages.put(("info",v)),force)
                messages.put(("done",data))
            except Exception as exc: messages.put(("error",str(exc)))
        threading.Thread(target=work,daemon=True).start()
        win.after(100,poll_index)
    def poll_index():
        nonlocal active,mapping,notes
        while True:
            try: kind,value=messages.get_nowait()
            except queue.Empty: break
            if kind=="info":
                if isinstance(value,tuple): mapping.setdefault(value[0],[]).append(value[1])
                elif not stop.is_set(): progress.set(value)
                continue
            active=False
            if closing_window: win.destroy(); return
            if kind=="error": progress.set("Index error — "+value)
            else:
                mapping,pages,notes=value
                prefix="Paused · partial results" if stop.is_set() else "Finished"
                progress.set(f"{prefix}   ·   {sum(map(len,mapping.values()))}/{len(rows)} PDFs   ·   {pages} unique pages checked   ·   {len(notes)} warnings")
            search_now()
        if active: win.after(150,poll_index)
    button(toolbar,"Search",search_now,True)
    button(buttons,"Open at page",open_page,True)
    button(buttons,"Copy passage",copy_hit)
    button(actions,"Update / resume",launch)
    button(actions,"Stop",cancel)
    button(actions,"Force OCR rebuild",lambda:launch(True))
    button(actions,"Index report",details)
    button(actions,"Close",close)
    entry.bind("<Return>",search_now)
    result.bind("<<TreeviewSelect>>",display)
    result.bind("<Double-1>",open_page)
    result.bind("<Return>",open_page)
    win.protocol("WM_DELETE_WINDOW",close)
    win.bind("<Escape>",lambda e:close() if win.grab_current()==win else None)
    launch()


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
    values=["☑" if r["Use"] else "☐",i+1,r.get("Duplicate") or r["Status"],r["Year"],r["Proposed"],Path(r["Source"]).name,r["Location"]]
    if tree.exists(str(i)): tree.item(str(i),values=values)
    else: tree.insert("", "end",iid=str(i),values=values)
    tree.item(str(i),tags=("duplicate" if r.get("Duplicate") else "odd" if i%2 else "even",))
    counts.set(f"{len(rows)} papers     {sum(bool(x['Use']) for x in rows)} checked     {sum(bool(x.get('Duplicate')) for x in rows)} duplicates")
def redraw(*args):
    duplicates(rows)
    for i in range(len(rows)): refresh(i)
    filter_rows()
    select()
def select(*args):
    i=current()
    if i is None or i>=len(rows): return
    r=rows[i]
    preview.configure(state="normal")
    preview.delete("1.0","end")
    for name,value in [("New name",r["Proposed"]),("Original",Path(r["Source"]).name),("File",r["Location"]),("Authors",r["Authors"]),("Standard",r.get("Standard","")),("DOI",("Unverified   " if r.get("Unverified") else "")+r["DOI"] or ("Unverified   "+r.get("Detected",""))),("Status",r["Status"]),("Provider",r.get("Provider","Local")),("Notes",r.get("Notes","")),("OCR",r.get("OCR","Off / not needed")),("Scan text",r.get("Excerpt",""))]:
        preview.insert("end",name+"\t","key")
        preview.insert("end",value+"\n")
    preview.configure(state="disabled")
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
                duplicates(rows)
                refresh(len(rows)-1)
                if len(rows)==1: tree.selection_set('0')
            elif k=="replace":
                i,new=v
                for key in ("Legacy","LegacyLocation","Imported"):
                    if key in rows[i] and new.get("Digest")==rows[i].get("Digest"): new[key]=rows[i][key]
                rows[i]=new
            elif k=="progress": status.set(v)
            else:
                busy=False
                redraw()
                select()
                status.set(v)
                persist()
                if k=="error": mb.showerror("PaperShelf",v)
                elif v.startswith(("Saved","Imported","Restored")): mb.showinfo("PaperShelf",v)
    except queue.Empty: pass
    root.after(100,poll)
def add(folder):
    if folder:
        d=fd.askdirectory()
        if not d: return
        paths=sorted(p for p in Path(d).glob("*.pdf") if p.is_file())
    else: paths=list(map(Path,fd.askopenfilenames(filetypes=[("PDF papers","*.pdf")])))
    view.set("All papers")
    search.set("")
    filter_rows()
    seen={Path(r[k]) for r in rows for k in ("Source","Location")}
    paths=[p for p in paths if p not in seen]
    use=online.get()
    use_ocr=ocr_enabled.get()
    def work():
        for n,p in enumerate(paths,1):
            events.put(("progress",f"Reading {n} of {len(paths)}   /   {p.name}"))
            events.put(("row",scan(p,use,use_ocr)))
            if use: time.sleep(.5)
        return f"Added {len(paths)} PDFs. Double-click to edit. Click Use to select. Amber rows indicate duplicates."
    task(work)
def toggle(e):
    i=tree.identify_row(e.y)
    if not busy and i and tree.identify_column(e.x)=="#1":
        r=rows[int(i)]
        r["Use"]=not r["Use"]
        refresh(int(i))
        filter_rows()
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
    def find_title():
        try:
            title=inputs["Title"].get().strip()
            if not title: return
            hits=crossref("?query.title="+quote(title[:300])+"&rows=5")["items"]
            for hit in hits:
                meta=record(hit)
                if mb.askyesno("Use this Crossref record?",meta["Title"]+"\n"+meta["Authors"]+"\n"+meta["Year"]+"   "+meta["DOI"],parent=win):
                    for k,v in meta.items(): inputs[k].set(v)
                    return
            mb.showinfo("Crossref","No record selected.",parent=win)
        except Exception as e: mb.showerror("Crossref",str(e),parent=win)
    ttk.Button(win,text="Search Crossref by title",command=find_title).grid(row=12,column=0,pady=8)
    ttk.Label(win,text="Detected DOI candidates   "+r.get("Detected","")[:65]).grid(row=12,column=1)
    ttk.Label(win,text="Standard ID").grid(row=13,column=0,pady=8)
    inputs["Standard"]=tk.StringVar(value=r.get("Standard",""))
    ttk.Entry(win,textvariable=inputs["Standard"],width=72).grid(row=13,column=1,padx=10)
    def accept():
        if not inputs["Title"].get().strip(): return mb.showwarning("Title","Enter the title.",parent=win)
        r.update({k:v.get().strip() for k,v in inputs.items()},Use=True,Status="Reviewed",Unverified=False)
        r["Provider"]="Manual"
        redraw()
        persist()
        win.destroy()
    ttk.Button(win,text="Fetch DOI from Crossref",command=fetch).grid(row=11,column=0,padx=8,pady=10)
    ttk.Button(win,text="Save details and include",command=accept).grid(row=11,column=1)
def apply(mode):
    if not rows: return mb.showinfo("PaperShelf","Add PDFs first.")
    selected=[r for r in rows if r["Use"]]
    if mode and (not selected or any(not r["Title"] for r in selected)):
        return mb.showwarning("Review","Check at least one paper and give each checked paper a title.")
    if mode and any(not visible(r) for r in selected):
        if not mb.askyesno("Filtered papers",f"Include all {len(selected)} checked files, including hidden rows?"): return
    if mode and any(r.get("Duplicate") for r in selected):
        if not mb.askyesno("Duplicates","Some checked papers appear more than once. Include the checked duplicates?"): return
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
        batch=[]
        if mode:
            for r in selected:
                try:
                    p=save_pdf(dict(r,Proposed=r["Plan"]),folder,mode==2)
                    if mode==2 and Path(r["Location"])!=p:
                        if not batch: history.append(batch)
                        batch.append([r["Location"],str(p),r["Digest"]])
                    r.update(Location=str(p),Status="Renamed" if mode==2 else "Copied",Use=False)
                    count+=1
                except Exception as e: r["Status"]="Failed: "+str(e)
                if mode==2: write_state(state_path,rows,history)
        events.put(("progress","Writing catalogue and references..."))
        dest=catalogue([dict(r,Proposed=r["Plan"]) for r in rows],folder)
        return "Saved Excel, CSV and Zotero files in\n"+str(dest)+(f"\n{count} of {len(selected)} PDFs processed. See Status for details." if mode else "")
    task(work)
def clear():
    if rows and not mb.askyesno("Clear library","Remove all records from this local library? PDFs and undo history will remain."): return
    tree.delete(*(str(i) for i in range(len(rows))))
    rows.clear()
    persist()
    db=state_path.with_name("fulltext-v1.sqlite")
    try:
        for ext in ("","-wal","-shm"): Path(str(db)+ext).unlink(missing_ok=True)
    except OSError as e: mb.showerror("Could not clear index",str(e))
    citation.delete("1.0","end")
    preview.configure(state="normal")
    preview.delete("1.0","end")
    preview.configure(state="disabled")
    counts.set("0 papers")
    status.set("List cleared. Files remain on disk.")
def openpdf():
    if current() is not None:
        try: os.startfile(rows[current()]["Location"])
        except OSError as e: mb.showerror("Open PDF",str(e))
def copy():
    root.clipboard_clear()
    root.clipboard_append(citation.get("1.0","end-1c"))
def find_next(*_):
    term=search.get().strip().casefold()
    if not term: return
    start=current()
    for offset in range(len(rows)):
        i=((start+1 if start is not None else 0)+offset)%len(rows)
        if visible(rows[i]):
            tree.selection_set(str(i))
            tree.see(str(i))
            return
    status.set("No matching papers.")
head=tk.Frame(root,bg="#103647")
head.pack(fill="x")
counts=tk.StringVar(value="0 papers")
tk.Label(head,text="PaperShelf",bg="#103647",fg="white",font=("Segoe UI",18,"bold"),pady=9).pack(side="left",padx=18)
tk.Label(head,text="LIBRARY    /    3.2",bg="#103647",fg="#93ded2",font=("Segoe UI",10,"bold")).pack(side="left")
tk.Label(head,textvariable=counts,bg="#103647",fg="white",font=("Segoe UI",10)).pack(side="right",padx=18)
bar=frame()
button(bar,"Add PDFs",lambda:add(False),True)
button(bar,"Add folder",lambda:add(True))
button(bar,"Import Excel",import_xlsx)
button(bar,"Clear library",clear)
ttk.Checkbutton(bar,text="Auto OCR (English)",variable=ocr_enabled).pack(side="left",padx=6)
ttk.Checkbutton(bar,text="Online lookup (DOI / title)",variable=online).pack(side="left",padx=12)
bar=frame()
ttk.Label(bar,text="Filename   ").pack(side="left")
combo=ttk.Combobox(bar,textvariable=pattern,state="readonly",width=32,values=["Author - Year - Title","Year - Author - Title","Title - Year","Author - Year - Title - DOI","Year - DOI - Title"])
combo.pack(side="left")
combo.bind("<<ComboboxSelected>>",redraw)
ttk.Checkbutton(bar,text="Keep L numbers",variable=keep,command=redraw).pack(side="left",padx=12)
search=tk.StringVar()
search_scope=tk.StringVar(value="All fields")
scope_box=ttk.Combobox(bar,textvariable=search_scope,values=["All fields","Author","Topic","Code"],width=10,state="readonly")
scope_box.pack(side="left",padx=4)
scope_box.bind("<<ComboboxSelected>>",filter_rows)
search.trace_add("write",filter_rows)
entry=ttk.Entry(bar,textvariable=search,width=22)
entry.pack(side="left")
entry.bind("<Return>",find_next)
button(bar,"Next",find_next)
button(bar,"Reset",lambda:search.set(""))
button(bar,"Full text",full_search,True)
root.bind("<Control-Shift-F>",full_search)
root.bind("<Control-f>",lambda e:entry.focus_set())
bar=frame()
ttk.Label(bar,text="Show  ").pack(side="left")
filters=ttk.Combobox(bar,textvariable=view,values=["All papers","Needs review","Matched","Duplicates","Checked","Processed","OCR","Standards","Imported"],state="readonly",width=16)
filters.pack(side="left",padx=5)
filters.bind("<<ComboboxSelected>>",filter_rows)
button(bar,"Retry unresolved",retry)
button(bar,"Review duplicates",review_duplicates)
button(bar,"Undo rename",undo)
button(bar,"Restore 2.1",restore_old)
button(bar,"Bulk export",export_dialog,True)
bottom=ttk.Frame(root)
bottom.pack(side="bottom",fill="x",padx=16,pady=10)
preview=tk.Text(bottom,height=4,wrap="word",font=("Segoe UI",10),tabs=(px(100),),bg="#e5eff3",fg="#163449",padx=10,pady=5,relief="flat",state="disabled")
preview.tag_configure("key",foreground="#14665d",font=("Segoe UI",10,"bold"))
scrollpreview=ttk.Scrollbar(bottom,command=preview.yview)
preview.configure(yscrollcommand=scrollpreview.set)
scrollpreview.place(relx=1,anchor="ne",height=px(82))
preview.pack(fill="x",padx=(0,18))
bar=ttk.Frame(bottom)
bar.pack(fill="x",pady=5)
button(bar,"Preview",show_pdf,True)
button(bar,"Open PDF",openpdf)
button(bar,"Edit details",edit)
combo=ttk.Combobox(bar,textvariable=fmt,state="readonly",width=14,values=list(styles))
combo.pack(side="left",padx=8)
combo.bind("<<ComboboxSelected>>",select)
button(bar,"Copy citation",copy)
citation=tk.Text(bottom,height=2,wrap="word",font=("Segoe UI",10),relief="flat",padx=8,pady=5)
citation.pack(fill="x")
bar=ttk.Frame(bottom)
bar.pack(fill="x",pady=8)
button(bar,"Copy checked to folder",lambda:apply(1),True)
button(bar,"Rename checked in place",lambda:apply(2))
button(bar,"Export Excel catalogue",lambda:apply(0))
ttk.Label(bottom,textvariable=status,wraplength=px(1100)).pack(anchor="w")
box=ttk.Frame(root)
box.pack(fill="both",expand=True,padx=16,pady=6)
cols=["Use","#","Status","Year","Proposed filename","Original filename","Current location"]
tree=ttk.Treeview(box,columns=cols,show="headings",selectmode="browse")
tree.tag_configure("duplicate",background="#fff0d3")
tree.tag_configure("odd",background="#f3f8fa")
for k,w in zip(cols,[50,45,160,65,480,340,420]):
    tree.heading(k,text=k)
    tree.column(k,width=px(w),minwidth=px(42),stretch=False,anchor='center' if w<100 else 'w')
for orient,side,axis in [("vertical","right","y"),("horizontal","bottom","x")]:
    scroll=ttk.Scrollbar(box,orient=orient,command=getattr(tree,axis+"view"))
    scroll.pack(side=side,fill=axis)
    tree.configure(**{axis+"scrollcommand":scroll.set})
tree.pack(fill="both",expand=True)
tree.bind("<<TreeviewSelect>>",select)
tree.bind("<Button-1>",toggle)
tree.bind("<Double-1>",edit)
root.protocol("WM_DELETE_WINDOW",close_app)
if "--check" in sys.argv:
    root.withdraw()
    rows.append(sample)
    refresh(0)
    tree.selection_set("0")
    select()
    assert sample["Proposed"] in preview.get("1.0","end")
    search.set("Sample paper")
    find_next()
    assert current()==0
    view.set("Duplicates")
    filter_rows()
    assert not tree.get_children()
    view.set("All papers")
    filter_rows()
    assert tree.get_children()==("0",)
    root.update()
    root.destroy()
    Path(sys.argv[-1]).write_text("\n".join(checks),encoding="utf-8")
else:
    if os.name=="nt":
        import msvcrt
        state_path.parent.mkdir(parents=True,exist_ok=True)
        lock=(state_path.parent/"active.lock").open("a+b")
        try: msvcrt.locking(lock.fileno(),msvcrt.LK_NBLCK,1)
        except OSError:
            mb.showwarning("PaperShelf","The library is already in use. Close the other window before restarting.")
            sys.exit()
    if state_path.exists():
        try:
            rows,history=read_state(state_path)
            for r in rows:
                if not r.get("Standard"): tag_standard(r)
                if not Path(r["Location"]).is_file(): r.update(Status="Missing file",Use=False)
            redraw()
            status.set(f"Reopened {len(rows)} papers. Library saved locally. Online lookup uses Crossref, OpenAlex and Semantic Scholar.")
        except Exception as e:
            mb.showerror("Library unavailable",str(e))
            sys.exit(1)
    poll()
    root.mainloop()

