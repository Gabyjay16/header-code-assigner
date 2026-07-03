import csv, json, re, tkinter as tk, threading
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox
try:
    from openpyxl import load_workbook, Workbook
except ImportError: load_workbook = Workbook = None

BG,PANEL,PANEL2,INK,MUTED,TEAL,GOLD,LINE="#101820","#18242E","#202F3B","#F3F0E8","#9CB0B8","#42B7A7","#D3A953","#30434E"
@dataclass
class Record: row:int; mat:str; code:str=""; name:str=""; new:bool=False
class Btn(tk.Button):
    def __init__(self,p,text,cmd,bg=TEAL):
        super().__init__(p,text=text,command=cmd,bg=bg,fg=INK,activebackground=bg,activeforeground=INK,relief="flat",bd=0,cursor="hand2",font=("Segoe UI Semibold",10),padx=16,pady=10)
class App(tk.Tk):
    def __init__(self):
        super().__init__(); self.title("Header Code Assigner"); self.geometry("1180x720"); self.minsize(980,620); self.config(bg=BG)
        self.file=None; self.sheets=[]; self.sheet=""; self.rows=[]; self.records=[]; self.actions=[]; self.log=[]; self.h=self.mc=self.cc=self.nc=-1
        self.voice_running=False; self.voice_thread=None; self.voice_generation=0; self.current_voice_mode="Off"; self.recovery=Path.home()/".header_assigner_session.json"; self.protocol("WM_DELETE_WINDOW",self.close); self.setup()
    def clear(self):
        for w in self.winfo_children(): w.destroy()
    def lab(self,p,t,s=10,c=INK,w="normal",**kw): return tk.Label(p,text=t,bg=p.cget("bg"),fg=c,font=("Segoe UI",s,w),**kw)
    def entry(self,p,v,**kw):
        font=kw.pop("font",("Segoe UI",11))
        return tk.Entry(p,textvariable=v,bg=PANEL2,fg=INK,insertbackground=INK,relief="flat",bd=0,highlightthickness=1,highlightbackground=LINE,highlightcolor=TEAL,font=font,**kw)
    def card(self,p,**kw): return tk.Frame(p,bg=PANEL,highlightbackground=LINE,highlightthickness=1,**kw)
    def setup(self):
        self.clear(); shell=tk.Frame(self,bg=BG); shell.pack(fill="both",expand=True,padx=70,pady=38)
        self.lab(shell,"HEADER CODE ASSIGNER",11,TEAL,"bold").pack(anchor="w"); self.lab(shell,"Student coding,\nwithout the friction.",30,INK,"bold",justify="left").pack(anchor="w",pady=(8,22))
        body=self.card(shell); body.pack(fill="both",expand=True); form=tk.Frame(body,bg=PANEL); form.pack(fill="both",expand=True,padx=34,pady=25)
        self.path=tk.StringVar(value=str(self.file or "")); self.year=tk.StringVar(); self.next=tk.StringVar(value="P001"); self.course=tk.StringVar(); self.course_code=tk.StringVar()
        for r,(title,var) in enumerate((("WORKBOOK OR CSV",self.path),("ACADEMIC YEAR",self.year),("STARTING CODE",self.next),("COURSE NAME",self.course),("COURSE CODE",self.course_code))):
            self.lab(form,title,9,MUTED,"bold").grid(row=r,column=0,sticky="w",pady=8); self.entry(form,var).grid(row=r,column=1,sticky="ew",padx=18,ipady=9)
            if r==0: Btn(form,"Browse",self.pick,PANEL2).grid(row=r,column=2)
        Btn(form,"Begin session  →",self.begin).grid(row=5,column=0,columnspan=3,sticky="ew",pady=(18,0)); form.columnconfigure(1,weight=1)
        if self.recovery.exists(): Btn(form,"Resume last session",self.resume,PANEL2).grid(row=6,column=0,columnspan=3,sticky="ew",pady=(9,0))
    def pick(self):
        f=filedialog.askopenfilename(filetypes=[("Student data","*.xlsx *.xlsm *.csv"),("All files","*.*")])
        if f: self.file=Path(f); self.path.set(f)
    def begin(self):
        try:
            self.file=Path(self.path.get().strip())
            if not self.file.is_file(): raise ValueError("Choose a valid workbook or CSV file.")
            if not self.year.get().strip() or not self.next.get().strip(): raise ValueError("Enter the academic year and starting code.")
            if self.file.suffix.lower()==".csv": self.sheets=[self.file.stem]
            elif self.file.suffix.lower() in (".xlsx",".xlsm"):
                if not load_workbook: raise RuntimeError("Excel support needs openpyxl. See README.txt.")
                wb=load_workbook(self.file,read_only=True); self.sheets=wb.sheetnames; wb.close()
            else: raise ValueError("Use .xlsx, .xlsm, or .csv.")
            self.pick_sheet() if len(self.sheets)>1 else self.open_sheet(self.sheets[0])
        except Exception as e: messagebox.showerror("Cannot begin",str(e),parent=self)
    def pick_sheet(self):
        self.clear(); p=tk.Frame(self,bg=BG); p.pack(fill="both",expand=True,padx=90,pady=55); self.lab(p,"Choose a course sheet",26,INK,"bold").pack(anchor="w")
        q=tk.StringVar(); e=self.entry(p,q); e.pack(fill="x",ipady=11,pady=18); box=tk.Listbox(p,bg=PANEL,fg=INK,selectbackground="#298D82",relief="flat",font=("Segoe UI Semibold",12)); box.pack(fill="both",expand=True)
        def fill(*_):
            box.delete(0,"end")
            for n in self.sheets:
                if q.get().lower() in n.lower(): box.insert("end",n)
        def choose(_=None):
            if box.curselection(): self.open_sheet(box.get(box.curselection()[0]))
        q.trace_add("write",fill); box.bind("<Double-1>",choose); box.bind("<Return>",choose); fill(); e.focus_set(); Btn(p,"Open selected sheet",choose).pack(fill="x",pady=(14,0))
    def open_sheet(self,name):
        self.sheet=name
        if self.file.suffix.lower()==".csv":
            with self.file.open("r",encoding="utf-8-sig",newline="") as f: self.rows=[list(r) for r in csv.reader(f)]
        else:
            wb=load_workbook(self.file,data_only=False); ws=wb[name]; self.rows=[["" if v is None else v for v in r] for r in ws.iter_rows(values_only=True)]; wb.close()
        self.headers(); self.cache(); self.main()
    def headers(self):
        self.h=self.mc=self.cc=self.nc=-1
        for ri,row in enumerate(self.rows[:20]):
            hs=[re.sub(r"[\r\n\s]+","",str(x).lower()) for x in row]
            for i,x in enumerate(hs):
                if self.mc<0 and ("matricul" in x or x in ("mat","id") or "registration" in x): self.mc=i
                if self.cc<0 and ("headercode" in x or "code" in x or x=="hc"): self.cc=i
                if self.nc<0 and ("name" in x or "nom" in x or "student" in x): self.nc=i
            if self.mc>=0: self.h=ri; break
            self.mc=self.cc=self.nc=-1
        if self.h<0: raise ValueError("No Matricule column found in the first 20 rows.")
        if self.cc<0: self.cc=len(self.rows[self.h]); self.rows[self.h].append("Header Code")
    def cell(self,row,i): return str(row[i]) if 0<=i<len(row) and row[i] is not None else ""
    def cache(self):
        self.records=[]
        for ri in range(self.h+1,len(self.rows)):
            row=self.rows[ri]; mat=self.cell(row,self.mc).strip()
            if mat: self.records.append(Record(ri,mat,self.cell(row,self.cc).strip(),self.cell(row,self.nc).strip() if self.nc>=0 else ""))
    def main(self):
        self.clear(); top=tk.Frame(self,bg=PANEL,height=76); top.pack(fill="x"); top.pack_propagate(False); self.lab(top,self.course.get() or self.sheet,16,INK,"bold").pack(side="left",padx=26); self.stats=self.lab(top,"",10,MUTED); self.stats.pack(side="right",padx=26)
        a=tk.Frame(self,bg=BG); a.pack(fill="both",expand=True,padx=18,pady=18); left=self.card(a,width=250); left.pack(side="left",fill="y"); left.pack_propagate(False); center=self.card(a); center.pack(side="left",fill="both",expand=True,padx=14); right=self.card(a,width=220); right.pack(side="right",fill="y"); right.pack_propagate(False)
        self.lab(left,"RECENT ACTIVITY",10,GOLD,"bold").pack(anchor="w",padx=16,pady=(18,10)); self.history=tk.Listbox(left,bg=PANEL,fg=MUTED,relief="flat",bd=0,highlightthickness=0,font=("Cascadia Mono",9)); self.history.pack(fill="both",expand=True,padx=12,pady=(0,12)); self.history.bind("<Double-1>",self.edit_history); self.history.bind("<Return>",self.edit_history)
        core=tk.Frame(center,bg=PANEL); core.place(relx=.5,rely=.42,anchor="center",relwidth=.82); self.lab(core,"Scan or type a matricule",22,INK,"bold").pack(); self.lab(core,"Press Enter to assign the next code",10,MUTED).pack(pady=(5,20))
        self.query=tk.StringVar(); self.search=self.entry(core,self.query,justify="center",font=("Cascadia Mono",28,"bold")); self.search.pack(fill="x",ipady=18); self.search.bind("<Return>",self.find); self.status=self.lab(core,"Ready",11,MUTED); self.status.pack(pady=15); self.latest=self.lab(core,"",12,TEAL,"bold",justify="center"); self.latest.pack()
        self.auto=tk.BooleanVar(value=True); tk.Checkbutton(right,text="Auto-match exact year",variable=self.auto,bg=PANEL,fg=INK,activebackground=PANEL,activeforeground=INK,selectcolor=PANEL2).pack(anchor="w",padx=16,pady=(16,6))
        self.talkback=tk.BooleanVar(value=True); tk.Checkbutton(right,text="Voice talk-back",variable=self.talkback,bg=PANEL,fg=INK,activebackground=PANEL,activeforeground=INK,selectcolor=PANEL2).pack(anchor="w",padx=16,pady=(2,6))
        self.voice_mode=tk.StringVar(value=self.current_voice_mode); modes=tk.OptionMenu(right,self.voice_mode,"Off","Offline","Online",command=self.set_voice_mode); modes.config(bg=PANEL2,fg=INK,relief="flat",highlightthickness=0); modes["menu"].config(bg=PANEL2,fg=INK); modes.pack(fill="x",padx=16,pady=5)
        self.voice_btn=Btn(right,"Start voice listening",self.toggle_voice,PANEL2); self.voice_btn.pack(fill="x",padx=16,pady=5); Btn(right,"Search document",self.document_search,PANEL2).pack(fill="x",padx=16,pady=5)
        for t,c,col in (("Skip next code",self.skip,PANEL2),("Undo last action",self.undo,GOLD),("Switch sheet",self.pick_sheet,PANEL2),("Save / Export",self.export,TEAL)): Btn(right,t,c,col).pack(fill="x",padx=16,pady=6)
        self.refresh(); self.search.focus_set()
    def speak(self,text):
        if not getattr(self,"talkback",None) or not self.talkback.get(): return
        def work():
            try:
                import pyttsx3; engine=pyttsx3.init(); engine.setProperty("rate",175); engine.say(text); engine.runAndWait()
            except Exception as exc: self.after(0,lambda msg=str(exc):self.status.config(text="Talk-back unavailable: "+msg,fg=GOLD))
        threading.Thread(target=work,daemon=True).start()
    def set_voice_mode(self,mode):
        self.current_voice_mode=mode
        if mode=="Off": self.stop_voice()
        else:
            if self.voice_running: self.stop_voice()
            self.after(75,self.start_voice)
    def toggle_voice(self):
        if self.voice_running: self.stop_voice()
        elif self.voice_mode.get()=="Off": self.voice_mode.set("Online"); self.current_voice_mode="Online"; self.start_voice()
        else: self.start_voice()
    def start_voice(self):
        if self.voice_running:return
        self.current_voice_mode=self.voice_mode.get(); self.voice_running=True; self.voice_generation+=1; generation=self.voice_generation
        self.voice_btn.config(text="Stop voice listening",bg=TEAL); self.status.config(text=f"{self.voice_mode.get()} voice listening continuously…",fg=TEAL)
        self.voice_thread=threading.Thread(target=self.voice_loop,args=(generation,),daemon=True); self.voice_thread.start()
    def stop_voice(self):
        self.voice_running=False; self.voice_generation+=1
        if hasattr(self,"voice_btn"): self.voice_btn.config(text="Start voice listening",bg=PANEL2)
        if hasattr(self,"status"): self.status.config(text="Voice listening stopped",fg=MUTED)
    def voice_loop(self,generation):
        try:
            import speech_recognition as sr; rec=sr.Recognizer(); rec.dynamic_energy_threshold=True
            while self.voice_running and generation==self.voice_generation:
                try:
                    with sr.Microphone() as source:
                        rec.adjust_for_ambient_noise(source,duration=.35); audio=rec.listen(source,timeout=3,phrase_time_limit=8)
                    text=rec.recognize_sphinx(audio) if self.current_voice_mode=="Offline" else rec.recognize_google(audio)
                    text=text.strip()
                    if text: self.after(0,lambda value=text:(self.query.set(value),self.find()))
                except sr.WaitTimeoutError: continue
                except sr.UnknownValueError: continue
                except Exception as exc:
                    self.after(0,lambda msg=str(exc):self.status.config(text="Voice retrying: "+msg,fg=GOLD))
        except Exception as exc:
            self.after(0,lambda msg=str(exc):self.status.config(text="Voice unavailable: "+msg,fg=GOLD))
            self.after(0,self.stop_voice)
    def matching(self,q):
        q=q.strip().lower(); return [r for r in self.records if q in r.name.lower() or q in r.mat.lower() or q in r.code.lower()]
    def show_record(self,r):
        self.latest.config(text=f"{r.name or 'Unnamed student'}\n{r.mat}  ·  {r.code or 'No code assigned'}"); self.status.config(text=f"Found on row {r.row+1}",fg=TEAL); self.speak(f"Found {r.name or r.mat}")
    def document_search(self):
        w=tk.Toplevel(self); w.title("Search current document"); w.config(bg=BG); w.geometry("680x470"); w.transient(self)
        self.lab(w,"Search current document",20,INK,"bold").pack(anchor="w",padx=24,pady=(22,4)); self.lab(w,"Type a name, matricule, or assigned code.",10,MUTED).pack(anchor="w",padx=24)
        v=tk.StringVar(); e=self.entry(w,v); e.pack(fill="x",padx=24,pady=16,ipady=10); box=tk.Listbox(w,bg=PANEL,fg=INK,selectbackground="#298D82",relief="flat",font=("Segoe UI",11),exportselection=False); box.pack(fill="both",expand=True,padx=24,pady=(0,12)); found=[]
        def search(*_):
            box.delete(0,"end"); found[:]=self.matching(v.get()) if v.get().strip() else []
            for r in found: box.insert("end",f"{r.name or 'Unnamed'}  •  {r.mat}  •  {r.code or 'No code'}  •  Row {r.row+1}")
            if found: box.selection_set(0); box.activate(0)
        def use(_=None):
            if box.curselection(): r=found[box.curselection()[0]]; w.destroy(); self.show_record(r)
        v.trace_add("write",search); box.bind("<Double-1>",use); box.bind("<Return>",use); e.bind("<Down>",lambda _:(box.focus_set(),box.selection_set(0)) if found else None); Btn(w,"Show selected student",use).pack(fill="x",padx=24,pady=(0,20)); e.focus_set()
    def find(self,_=None):
        q=re.sub(r"\s+","",self.query.get()).lower(); self.query.set("")
        if not q:return
        matches=[r for r in self.records if q in r.mat.lower()]
        if self.auto.get() and len(matches)>1:
            y=self.year.get().strip().lower(); exact=[r for r in matches if y and y in r.mat.lower()]
            if len(exact)==1: matches=exact
        if not matches:
            v=self.ask(f"UBA{self.year.get().strip()}{q}".upper())
            if v:self.create(v.upper())
        elif len(matches)==1:self.process(matches[0])
        else:self.choose(matches)
    def ask(self,initial):
        w=tk.Toplevel(self); w.title("Matricule not found"); w.config(bg=BG); w.geometry("620x500"); w.transient(self); w.grab_set(); out=[]
        self.lab(w,"Matricule not found",20,INK,"bold").pack(anchor="w",padx=24,pady=(22,4)); self.lab(w,"Search by student name before creating a new record.",10,MUTED).pack(anchor="w",padx=24)
        sv=tk.StringVar(); se=self.entry(w,sv); se.pack(fill="x",padx=24,pady=(16,8),ipady=9); results=tk.Listbox(w,bg=PANEL,fg=INK,selectbackground="#298D82",relief="flat",font=("Segoe UI",10),exportselection=False); results.pack(fill="both",expand=True,padx=24,pady=(0,12)); found=[]
        def search(*_):
            results.delete(0,"end"); found.clear(); found.extend(self.matching(sv.get()) if sv.get().strip() else [])
            for r in found: results.insert("end",f"{r.name or 'Unnamed'}  •  {r.mat}  •  {r.code or 'No code'}")
            if found: results.selection_set(0); results.activate(0)
        def use(_=None):
            if results.curselection(): r=found[results.curselection()[0]]; w.destroy(); self.show_record(r)
        sv.trace_add("write",search); results.bind("<Double-1>",use); results.bind("<Return>",use); se.bind("<Down>",lambda _:(results.focus_set(),results.selection_set(0)) if found else None); Btn(w,"Use selected student",use,PANEL2).pack(fill="x",padx=24)
        self.lab(w,"Or confirm a genuinely new matricule:",9,MUTED).pack(anchor="w",padx=24,pady=(12,3)); v=tk.StringVar(value=initial); e=self.entry(w,v,justify="center"); e.pack(fill="x",padx=24,pady=(0,9),ipady=9); e.selection_range(0,"end")
        def done(_=None): out.append(v.get().strip()); w.destroy()
        e.bind("<Return>",done); se.bind("<Tab>",lambda _:(e.focus_set(),"break")); Btn(w,"Create & assign",done).pack(fill="x",padx=24,pady=(0,18)); se.focus_set(); self.wait_window(w); return out[0] if out else ""
    def choose(self,rs):
        w=tk.Toplevel(self); w.title("Choose matching student"); w.config(bg=BG); w.geometry("650x420"); w.transient(self); w.grab_set(); self.lab(w,"Several records match",20,INK,"bold").pack(anchor="w",padx=24,pady=(22,8)); box=tk.Listbox(w,bg=PANEL,fg=INK,selectbackground="#298D82",relief="flat",font=("Segoe UI",11),exportselection=False); box.pack(fill="both",expand=True,padx=24,pady=10)
        for r in rs: box.insert("end",f"{r.mat}  •  {r.name or 'Unnamed'}  •  Row {r.row+1}  •  {r.code or 'Ready'}")
        def done(_=None):
            if box.curselection(): r=rs[box.curselection()[0]]; w.destroy(); self.process(r)
        box.selection_set(0); box.activate(0); box.focus_set(); box.bind("<Double-1>",done); box.bind("<Return>",done); Btn(w,"Use selected record",done).pack(fill="x",padx=24,pady=(5,20))
    def process(self,r):
        if r.code and not messagebox.askyesno("Already coded",f"{r.mat} already has {r.code}. Replace with {self.next.get()}?",parent=self): return
        self.assign(r)
    def create(self,mat):
        if any(r.mat.upper()==mat.upper() for r in self.records): messagebox.showwarning("Duplicate","That matricule already exists."); return
        row=[""]*max(len(self.rows[self.h]),self.cc+1,self.mc+1); row[self.mc]=mat; self.rows.append(row); r=Record(len(self.rows)-1,mat,new=True); self.records.append(r); self.assign(r)
    def inc(self,c):
        m=re.search(r"(\d+)$",c); return c if not m else c[:m.start()]+str(int(m.group())+1).zfill(len(m.group()))
    def assign(self,r):
        old=r.code; c=self.next.get(); self.actions.append(("assign",r,old,c))
        while len(self.rows[r.row])<=self.cc:self.rows[r.row].append("")
        self.rows[r.row][self.cc]=c; r.code=c; self.next.set(self.inc(c)); self.log.append({"type":"assign","row":r.row,"mat":r.mat,"code":c}); self.latest.config(text=f"{r.name or 'Student'}\n{r.mat}  ·  {c}"); self.status.config(text="Code assigned",fg=TEAL); self.refresh(); self.save(); self.bell(); self.speak(f"Code {c} assigned to {r.name or r.mat}")
    def skip(self):
        c=self.next.get(); self.actions.append(("skip",None,"",c)); self.next.set(self.inc(c)); self.log.append({"type":"note","text":f"SKIPPED {c}"}); self.status.config(text=f"Skipped {c}",fg=GOLD); self.refresh(); self.save()
    def undo(self):
        if not self.actions:return
        kind,r,old,c=self.actions.pop(); self.next.set(c)
        if kind=="assign": r.code=old; self.rows[r.row][self.cc]=old
        self.log.append({"type":"note","text":"UNDO complete"}); self.refresh(); self.save()
    def refresh(self):
        done=sum(bool(r.code) for r in self.records); self.stats.config(text=f"YEAR {self.year.get()}   ·   NEXT {self.next.get()}   ·   {done}/{len(self.records)} CODED"); self.history.delete(0,"end"); self.history_map=[]
        by_row={r.row:r for r in self.records}
        for item in reversed(self.log[-100:]):
            if isinstance(item,dict) and item.get("type")=="assign":
                r=by_row.get(item.get("row")); name=(r.name if r else "") or "Unnamed student"; mat=r.mat if r else item.get("mat",""); code=r.code if r else item.get("code","")
                self.history.insert("end",f"{name} • {mat} → {code}"); self.history_map.append(r)
            else:
                text=item.get("text","") if isinstance(item,dict) else str(item); self.history.insert("end",text); self.history_map.append(None)
    def edit_history(self,_=None):
        if not self.history.curselection(): return
        r=self.history_map[self.history.curselection()[0]]
        if not r:return
        w=tk.Toplevel(self); w.title("Edit student record"); w.config(bg=BG); w.geometry("520x390"); w.transient(self); w.grab_set(); self.lab(w,"Edit student record",20,INK,"bold").pack(anchor="w",padx=24,pady=(22,12))
        nv,mv,cv=tk.StringVar(value=r.name),tk.StringVar(value=r.mat),tk.StringVar(value=r.code)
        fields=[]
        for label,var in (("Student name",nv),("Matricule",mv),("Assigned code",cv)):
            self.lab(w,label,9,MUTED,"bold").pack(anchor="w",padx=24,pady=(7,3)); field=self.entry(w,var); field.pack(fill="x",padx=24,ipady=8); fields.append(field)
        def save_edit(_=None):
            name,mat,code=nv.get().strip(),mv.get().strip().upper(),cv.get().strip().upper()
            if not mat: messagebox.showwarning("Missing matricule","Matricule cannot be empty.",parent=w); return
            if self.nc<0:
                self.nc=len(self.rows[self.h]); self.rows[self.h].append("Student Name")
            for col,val in ((self.nc,name),(self.mc,mat),(self.cc,code)):
                while len(self.rows[r.row])<=col:self.rows[r.row].append("")
                self.rows[r.row][col]=val
            r.name,r.mat,r.code=name,mat,code; w.destroy(); self.refresh(); self.save(); self.show_record(r)
        for field in fields: field.bind("<Return>",save_edit)
        Btn(w,"Save changes",save_edit).pack(fill="x",padx=24,pady=20); fields[0].focus_set(); fields[0].selection_range(0,"end")
    def export(self):
        target=filedialog.asksaveasfilename(initialfile=f"{self.file.stem}_coded{self.file.suffix}",defaultextension=self.file.suffix,filetypes=[("Excel workbook","*.xlsx"),("CSV file","*.csv")])
        if not target:return
        try:
            p=Path(target)
            if p.suffix.lower()==".csv":
                with p.open("w",encoding="utf-8-sig",newline="") as f:csv.writer(f).writerows(self.rows)
            else:
                if not Workbook:raise RuntimeError("Install openpyxl first.")
                wb=Workbook(); ws=wb.active; ws.title=self.sheet[:31]
                for row in self.rows:ws.append(row)
                ws.freeze_panes=f"A{self.h+2}"; wb.save(p)
            messagebox.showinfo("Saved",f"Your coded file is ready:\n{p}")
        except Exception as e:messagebox.showerror("Save failed",str(e))
    def save(self):
        if not self.file:return
        d={"file":str(self.file),"sheet":self.sheet,"year":self.year.get(),"next":self.next.get(),"course":self.course.get(),"course_code":self.course_code.get(),"rows":self.rows,"log":self.log}
        try:self.recovery.write_text(json.dumps(d,default=str),encoding="utf-8")
        except OSError:pass
    def resume(self):
        try:
            d=json.loads(self.recovery.read_text(encoding="utf-8")); self.file=Path(d["file"]); self.path.set(d["file"]); self.year.set(d["year"]); self.next.set(d["next"]); self.course.set(d.get("course","")); self.course_code.set(d.get("course_code","")); self.sheet=d["sheet"]; self.rows=d["rows"]; self.log=d.get("log",[]); self.headers(); self.cache(); self.main()
        except Exception as e:messagebox.showerror("Cannot resume",str(e))
    def close(self):
        if self.rows:self.save()
        self.destroy()
if __name__=="__main__": App().mainloop()










