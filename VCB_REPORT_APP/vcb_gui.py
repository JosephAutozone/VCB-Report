"""VCB local-only GUI. Publication and email deliberately disabled."""
import sys
import subprocess
import threading
import queue
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import date

ROOT=Path(__file__).resolve().parent
class App:
    def __init__(self,root):
        self.root=root;root.title('VCB List Report | Local Test');root.geometry('790x600');root.minsize(620,500)
        self.messages=queue.Queue();self.busy=False
        outer=ttk.Frame(root,padding=16);outer.pack(fill='both',expand=True)
        ttk.Label(outer,text='VCB List Report',font=('Segoe UI',18,'bold')).pack(anchor='w')
        ttk.Label(outer,text='Local testing only | No shared publication or email').pack(anchor='w',pady=(0,12))
        form=ttk.LabelFrame(outer,text='Local report generation',padding=10);form.pack(fill='x')
        self.folder=tk.StringVar(value=str(ROOT/'VCB_ORACLE_TEST'))
        self.seed=tk.StringVar()
        self.day=tk.StringVar(value=date.today().isoformat())
        ttk.Label(form,text='Test root:').grid(row=0,column=0,sticky='w')
        ttk.Entry(form,textvariable=self.folder).grid(row=0,column=1,sticky='ew',padx=5)
        ttk.Button(form,text='Browse',command=self.browse_root).grid(row=0,column=2)
        ttk.Label(form,text='Seed report (optional):').grid(row=1,column=0,sticky='w')
        ttk.Entry(form,textvariable=self.seed).grid(row=1,column=1,sticky='ew',padx=5,pady=5)
        ttk.Button(form,text='Browse',command=self.browse_seed).grid(row=1,column=2)
        ttk.Label(form,text='Report date YYYY-MM-DD:').grid(row=2,column=0,sticky='w')
        ttk.Entry(form,textvariable=self.day,width=18).grid(row=2,column=1,sticky='w',padx=5)
        form.columnconfigure(1,weight=1)
        bar=ttk.Frame(outer);bar.pack(fill='x',pady=12)
        self.buttons=[]
        for label,fn in [('Check configuration',self.check),('Configure Oracle',self.configure),('Dry run',lambda:self.run(False)),('Generate local',lambda:self.run(True))]:
            b=ttk.Button(bar,text=label,command=fn);b.pack(side='left',padx=(0,7));self.buttons.append(b)
        disabled=ttk.Frame(outer);disabled.pack(fill='x',pady=(0,10))
        ttk.Button(disabled,text='Publish report (not validated)',state='disabled').pack(side='left',padx=(0,8))
        ttk.Button(disabled,text='Send email (not integrated)',state='disabled').pack(side='left')
        self.status=tk.StringVar(value='Ready. Run Check configuration first.')
        ttk.Label(outer,textvariable=self.status).pack(anchor='w')
        box=ttk.Frame(outer);box.pack(fill='both',expand=True,pady=8)
        self.log=tk.Text(box,height=15,wrap='word',state='disabled');self.log.pack(side='left',fill='both',expand=True)
        sc=ttk.Scrollbar(box,command=self.log.yview);sc.pack(side='right',fill='y');self.log.configure(yscrollcommand=sc.set)
        root.after(100,self.poll)
    def append(self,text):
        self.log.configure(state='normal');self.log.insert('end',text+'\n');self.log.see('end');self.log.configure(state='disabled')
    def browse_root(self):
        value=filedialog.askdirectory(initialdir=str(ROOT));
        if value:self.folder.set(value)
    def browse_seed(self):
        value=filedialog.askopenfilename(filetypes=[('Excel report','*.xlsx')]);
        if value:self.seed.set(value)
    def start(self,worker):
        if self.busy:return
        self.busy=True
        for b in self.buttons:b.configure(state='disabled')
        self.status.set('Working...')
        threading.Thread(target=self.background,args=(worker,),daemon=True).start()
    def background(self,worker):
        try:worker()
        except Exception as exc:self.messages.put(('line','ERROR: '+str(exc)))
        finally:self.messages.put(('done',None))
    def poll(self):
        try:
            while True:
                kind,value=self.messages.get_nowait()
                if kind=='line':self.append(value)
                elif kind=='done':
                    self.busy=False
                    for b in self.buttons:b.configure(state='normal')
                    self.status.set('Ready. Review results above.')
        except queue.Empty:pass
        self.root.after(100,self.poll)
    def command(self,args):
        # Subprocess is non-interactive; never log credentials.
        flags=getattr(subprocess,'CREATE_NO_WINDOW',0)
        proc=subprocess.run([sys.executable,*args],cwd=str(ROOT),capture_output=True,text=True,encoding='utf-8',errors='replace',creationflags=flags)
        for line in (proc.stdout+'\n'+proc.stderr).splitlines():
            if line.strip():self.messages.put(('line',line))
        self.messages.put(('line',f'Exit code: {proc.returncode}'))
    def check(self):
        def worker():
            import keyring,openpyxl,oracledb,win32com.client
            from vcb_oracle_config import read_config,SERVICE
            self.messages.put(('line','Python: '+sys.executable))
            self.messages.put(('line',f'Excel {openpyxl.__version__} | Oracle driver {oracledb.__version__}'))
            cfg=read_config();self.messages.put(('line','Oracle config: user and DSN present'))
            self.messages.put(('line','Oracle password stored: '+str(bool(keyring.get_password(SERVICE,cfg['user'])))))
            try:
                import finance_email_service
                self.messages.put(('line','Email Service import: OK (sending disabled)'))
            except ImportError:self.messages.put(('line','Email Service import: NOT AVAILABLE'))
            self.command(['vcb_oracle_config.py','check'])
        self.start(worker)
    def configure(self):
        if self.busy:return
        dialog=tk.Toplevel(self.root);dialog.title('Configure Oracle');dialog.transient(self.root);dialog.grab_set();dialog.resizable(False,False)
        fields={}
        for idx,(label,secret) in enumerate([('Oracle user',False),('DSN (host:port/service)',False),('Password',True)]):
            ttk.Label(dialog,text=label).grid(row=idx,column=0,padx=12,pady=7,sticky='w')
            var=tk.StringVar();fields[label]=var
            ttk.Entry(dialog,textvariable=var,width=46,show='*' if secret else '').grid(row=idx,column=1,padx=12,pady=7)
        def save():
            user=fields['Oracle user'].get().strip();dsn=fields['DSN (host:port/service)'].get().strip();pwd=fields['Password'].get()
            if not user or not dsn or not pwd or any(c.isspace() for c in dsn):
                messagebox.showerror('Invalid configuration','Enter user, DSN and password.',parent=dialog);return
            try:
                import keyring
                from vcb_oracle_config import SERVICE,CONFIG
                import json
                keyring.set_password(SERVICE,user,pwd)
                CONFIG.parent.mkdir(parents=True,exist_ok=True)
                CONFIG.write_text(json.dumps({'user':user,'dsn':dsn},indent=2),encoding='utf-8')
                fields['Password'].set('');dialog.destroy()
                self.append('Oracle configuration saved. Use Check configuration to verify connectivity.')
            except Exception as exc:messagebox.showerror('Configuration error',str(exc),parent=dialog)
        ttk.Button(dialog,text='Save',command=save).grid(row=3,column=1,pady=12,sticky='e',padx=12)
    def run(self,apply):
        try:day=date.fromisoformat(self.day.get().strip())
        except ValueError:messagebox.showerror('Invalid date','Use YYYY-MM-DD');return
        folder=Path(self.folder.get().strip()).resolve()
        if not folder.is_dir():messagebox.showerror('Missing folder','Create the local test root first.');return
        # Restrict GUI output to an explicit child of this project, never UNC/network paths.
        if folder==ROOT or ROOT not in folder.parents or not folder.name.startswith('VCB_'):
            messagebox.showerror('Unsafe location','Use a VCB_* test folder inside VCB_REPORT_APP.');return
        seed=self.seed.get().strip()
        if seed and not Path(seed).is_file():messagebox.showerror('Missing seed','Select an existing XLSX file.');return
        if apply and not messagebox.askyesno('Local generation','Generate report and audit inside this local test folder only?'):return
        args=['vcb_local_v8.py','--test-root',str(folder),'--date',day.isoformat(),'--source','oracle']
        if seed:args+=['--seed-report',str(Path(seed).resolve())]
        if apply:args+=['--apply']
        self.start(lambda:self.command(args))

if __name__=='__main__':
    root=tk.Tk();App(root);root.mainloop()
