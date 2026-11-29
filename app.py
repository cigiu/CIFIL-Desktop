import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import sqlite3, os, sys, datetime, re, socket, threading, queue, secrets, json, ipaddress
from reportlab.graphics.barcode.qr import QrCodeWidget
from pathlib import Path
from PIL import Image, ImageTk
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image as PDFImage, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.graphics.barcode import code128
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from xml.sax.saxutils import escape
BASE=Path(os.getenv('LOCALAPPDATA',str(Path.home())))/'CiFil Desktop'; BASE.mkdir(exist_ok=True)
ASSET=Path(getattr(sys,'_MEIPASS',Path(__file__).parent))/'logo.jpg'
DB=BASE/'archivio.sqlite'; db=sqlite3.connect(DB); db.execute('PRAGMA foreign_keys=ON')
db.executescript('''CREATE TABLE IF NOT EXISTS bags(id INTEGER PRIMARY KEY, seal TEXT, movement TEXT, expected INTEGER, created TEXT, closed TEXT, note TEXT); CREATE TABLE IF NOT EXISTS parcels(id INTEGER PRIMARY KEY, tracking TEXT, courier TEXT, movement TEXT, bag INTEGER REFERENCES bags(id), stamp TEXT, name TEXT, address TEXT, cod TEXT, raw TEXT, note TEXT);''')
def now(): return datetime.datetime.now().isoformat(sep=' ',timespec='seconds')
def parse(raw,courier):
 p=raw.split('|'); tracking=p[0].strip().upper(); name=address=cod=''
 if len(p)>6:
  name=p[3]; idx=next((i for i in range(5,min(9,len(p))) if re.fullmatch(r'\d{5}',p[i].strip())),None)
  if idx: address=' '.join(p[idx-1:idx+2]); courier='Poste Italiane' if p[2]==p[0] else 'SDA'
  if 'EXT-COD' in p:
   cod=next((x for x in p[p.index('EXT-COD')+1:p.index('EXT-COD')+4] if re.fullmatch(r'\d+[,.]\d{2}',x)), '')
 return tracking,courier,name,address,cod
def pdf_barcode(value):
 value=str(value)
 barcode=code128.Code128(value,barHeight=24,barWidth=.6,humanReadable=False)
 if barcode.width>225:
  barcode=code128.Code128(value,barHeight=24,barWidth=.6*225/barcode.width,humanReadable=False)
 text=Paragraph(escape(value),ParagraphStyle('Tracking',fontName='Helvetica',fontSize=9,leading=12,splitLongWords=True))
 return [barcode,Spacer(1,3),text]
class App:
 def __init__(self,r):
  self.r=r; r.title('CiFil Desktop 1.2'); r.geometry('1200x760'); self.bag=None
  self.move=tk.StringVar(value='Entrata'); self.courier=tk.StringVar(value='SDA'); self.scan=tk.StringVar(); self.query=tk.StringVar(); self.day=tk.StringVar(value=now()[:10]); self.status=tk.StringVar(); self.count=tk.StringVar()
  head=tk.Frame(r,bg='#172d49'); head.pack(fill='x'); im=Image.open(ASSET); im.thumbnail((210,75)); self.logo=ImageTk.PhotoImage(im); tk.Label(head,image=self.logo,bg='white').pack(side='left',padx=15,pady=8); tk.Label(head,text='ARCHIVIO SPEDIZIONI',fg='white',bg='#172d49',font=('Segoe UI',20,'bold')).pack(side='left')
  bar=ttk.Frame(r,padding=10); bar.pack(fill='x'); ttk.Label(bar,text='Movimento').pack(side='left'); self.mov=ttk.Combobox(bar,textvariable=self.move,values=['Entrata','Uscita','Resi'],state='readonly',width=12); self.mov.pack(side='left',padx=6); self.mov.bind('<<ComboboxSelected>>',lambda e:self.change()); ttk.Combobox(bar,textvariable=self.courier,values=['SDA','Poste Italiane'],state='readonly',width=18).pack(side='left');
  for label,fn in [('Nuovo BAG',self.newbag),('Riprendi BAG',self.resume),('Chiudi BAG',self.closebag),('Scansione libera',self.free)]: ttk.Button(bar,text=label,command=fn).pack(side='left',padx=3)
  ttk.Label(r,textvariable=self.count,font=('Segoe UI',16,'bold'),padding=10).pack(fill='x'); line=ttk.Frame(r,padding=10); line.pack(fill='x'); ttk.Label(line,text='Scansiona tracking + Invio').pack(side='left'); self.entry=ttk.Entry(line,textvariable=self.scan,font=('Segoe UI',17)); self.entry.pack(side='left',fill='x',expand=True,padx=8); self.entry.bind('<Return>',lambda e:self.add()); ttk.Button(line,text='Inserimento manuale',command=self.manual).pack(side='left'); ttk.Label(r,textvariable=self.status,padding=8).pack(fill='x')
  filt=ttk.Frame(r,padding=8); filt.pack(fill='x'); ttk.Label(filt,text='Data (AAAA-MM-GG, vuoto=tutte)').pack(side='left'); ttk.Entry(filt,textvariable=self.day,width=13).pack(side='left'); ttk.Label(filt,text=' Cerca tracking / sigillo').pack(side='left'); ttk.Entry(filt,textvariable=self.query).pack(side='left'); ttk.Button(filt,text='Cerca / aggiorna',command=self.refresh).pack(side='left'); ttk.Button(filt,text='Tutti i movimenti',command=self.free).pack(side='left')
  cols=['tracking','courier','movement','seal','stamp','name','address','cod']; self.tree=ttk.Treeview(r,columns=cols,show='headings',selectmode='extended'); self.tree.pack(fill='both',expand=True,padx=10); 
  for c,t,w in zip(cols,['Tracking','Corriere','Movimento','Sigillo','Data e ora','Nome','Indirizzo','COD'],[155,100,85,110,145,120,180,70]): self.tree.heading(c,text=t); self.tree.column(c,width=w)
  foot=ttk.Frame(r,padding=10); foot.pack(fill='x');
  for label,fn in [('PDF selezione / vista',lambda:self.export(False)),('Excel selezione / vista',lambda:self.export(True)),('Elimina selezionati',self.delete),('Backup',self.backup)]: ttk.Button(foot,text=label,command=fn).pack(side='left',padx=4)
  self.pc_queue=queue.Queue(maxsize=32); self.pc_socket=None; self.pc_token=''; self.pc_context=secrets.token_hex(8); self.pc_snapshot=None; self.pc_modal=False
  ttk.Button(foot,text='Scanner telefono',command=self.pc_pair).pack(side='left',padx=4)
  self.r.after(100,self.pc_poll); self.refresh(); self.entry.focus_set()
 def pc_pair(self):
  if self.pc_socket:
   self.pc_socket.close(); self.pc_socket=None; self.pc_token=''
  try:
   probe=socket.socket(socket.AF_INET,socket.SOCK_DGRAM)
   try: probe.connect(('192.0.2.1',80)); ip=probe.getsockname()[0]
   finally: probe.close()
   ip=simpledialog.askstring('Scanner telefono','Indirizzo IPv4 del PC (rete privata)',initialvalue=ip)
   if not ip:return
   if not ipaddress.IPv4Address(ip).is_private:raise ValueError('Usare una rete privata')
   server=socket.socket(); server.bind((ip,0)); server.listen(4); server.settimeout(1)
   self.pc_socket=server; self.pc_token=secrets.token_hex(16); token=self.pc_token
   threading.Thread(target=self.pc_listen,args=(server,token),daemon=True).start()
   code=f'CIFILPC|{ip}|{server.getsockname()[1]}|{token}'
   w=tk.Toplevel(self.r); w.title('Collega CiFil Android'); ttk.Label(w,text='Inquadra il QR da Altro > Scanner PC').pack(padx=12,pady=8)
   qr=QrCodeWidget(code); qr.qr.make(); modules=qr.qr.modules; scale=6; size=(len(modules)+8)*scale
   canvas=tk.Canvas(w,width=size,height=size,bg='white',highlightthickness=0); canvas.pack()
   for y,row in enumerate(modules):
    for x,dark in enumerate(row):
     if dark:canvas.create_rectangle((x+4)*scale,(y+4)*scale,(x+5)*scale,(y+5)*scale,fill='black',outline='')
   e=ttk.Entry(w,width=72); e.insert(0,code); e.pack(padx=10,pady=8); e.configure(state='readonly')
   def stop():
    if self.pc_socket is server:self.pc_socket=None; self.pc_token=''; server.close()
    w.destroy()
   ttk.Button(w,text='Disconnetti',command=stop).pack(pady=8)
   w.protocol('WM_DELETE_WINDOW',w.destroy)
  except Exception as e:messagebox.showerror('Scanner PC',str(e))
 def pc_listen(self,server,token):
  while self.pc_socket is server:
   try:conn,_=server.accept()
   except socket.timeout:continue
   except OSError:break
   with conn:
    try:
     conn.settimeout(5); data=conn.makefile('rb').readline(32769)
     if len(data)>32768:continue
     req=json.loads(data)
     if not secrets.compare_digest(str(req.get('token','')),token):continue
     reply=queue.Queue(1); self.pc_queue.put_nowait((token,req,reply)); result=reply.get(timeout=5)
     conn.sendall((json.dumps(result,ensure_ascii=False)+'\n').encode())
    except Exception:pass
 def pc_state(self):
  snapshot=(self.bag,self.move.get(),self.courier.get(),now()[:10])
  if snapshot!=self.pc_snapshot:self.pc_snapshot=snapshot; self.pc_context=secrets.token_hex(8)
  return dict(context=self.pc_context,summary=self.count.get(),movement=self.move.get(),courier=self.courier.get())
 def pc_poll(self):
  try:
   while True:
    token,req,reply=self.pc_queue.get_nowait(); result={'status':'error','message':'Sessione scaduta'}
    try:
     if token==self.pc_token and token:
      state=self.pc_state(); op=req.get('op')
      if op=='state':result=dict(status='ok',message='Collegato',**state)
      elif req.get('context')!=state['context']:result=dict(status='error',message='BAG o movimento cambiato: riconnetti',**state)
      elif op=='seal':
       raw=str(req.get('raw','')).strip(); expected=req.get('expected')
       if self.bag or not re.fullmatch(r'[A-Za-z0-9._-]{3,80}',raw) or type(expected)!=int or not 0<=expected<=100000:result=dict(status='error',message='Sigillo non valido o BAG già aperto',**state)
       else:
        self.bag=db.execute('INSERT INTO bags(seal,movement,expected,created) VALUES(?,?,?,?)',(raw,self.move.get(),expected,now())).lastrowid; db.commit(); self.refresh(); result=dict(status='ok',message='BAG aperto',**self.pc_state())
      elif op=='scan':
       raw=str(req.get('raw','')).strip(); t,c,n,a,cod=parse(raw,self.courier.get())
       if not re.fullmatch(r'[A-Z0-9][A-Z0-9._-]{2,79}',t):result=dict(status='error',message='Codice non valido',**state)
       elif db.execute('SELECT 1 FROM parcels WHERE tracking=? AND movement=? AND substr(stamp,1,10)=?',(t,self.move.get(),now()[:10])).fetchone():result=dict(status='duplicate',message='DUPLICATO: '+t,**state)
       else:
        db.execute('INSERT INTO parcels(tracking,courier,movement,bag,stamp,name,address,cod,raw,note) VALUES(?,?,?,?,?,?,?,?,?,?)',(t,c,self.move.get(),self.bag,now(),n,a,cod,raw,'')); db.commit(); self.refresh(); self.status.set('Telefono: '+t); self.r.bell(); result=dict(status='ok',message='Registrato: '+t,**self.pc_state())
    except Exception as e:db.rollback(); result={'status':'error','message':str(e)}
    reply.put_nowait(result)
  except queue.Empty:pass
  finally:self.r.after(100,self.pc_poll)
 def change(self):
  if self.bag: self.move.set(db.execute('SELECT movement FROM bags WHERE id=?',(self.bag,)).fetchone()[0]); messagebox.showinfo('BAG','Chiudi o sospendi il BAG prima di cambiare movimento.')
 def free(self): self.bag=None; self.refresh(); self.entry.focus_set()
 def newbag(self):
  seal=simpledialog.askstring('Nuovo BAG','Scansiona o digita il sigillo, poi Invio');
  if not seal or not seal.strip(): return
  expected=simpledialog.askinteger('Nuovo BAG','Pezzi previsti',minvalue=0,maxvalue=100000)
  if expected is None:return
  self.bag=db.execute('INSERT INTO bags(seal,movement,expected,created) VALUES(?,?,?,?)',(seal.strip(),self.move.get(),expected,now())).lastrowid; db.commit(); self.refresh(); self.entry.focus_set()
 def resume(self):
  rows=db.execute('SELECT id,seal,movement,expected FROM bags WHERE closed IS NULL ORDER BY id DESC').fetchall(); w=tk.Toplevel(self.r); w.title('BAG aperti'); l=tk.Listbox(w,width=70); l.pack(fill='both',expand=True)
  for a in rows:l.insert('end',f'{a[1]} | {a[2]} | previsti {a[3]}')
  def choose():
   if l.curselection(): self.bag,_,m,_=rows[l.curselection()[0]]; self.move.set(m); w.destroy(); self.refresh(); self.entry.focus_set()
  ttk.Button(w,text='Riprendi',command=choose).pack()
 def closebag(self):
  if not self.bag:return
  exp=db.execute('SELECT expected FROM bags WHERE id=?',(self.bag,)).fetchone()[0]; n=db.execute('SELECT count(*) FROM parcels WHERE bag=?',(self.bag,)).fetchone()[0]; note=''
  if n!=exp:
   if not messagebox.askyesno('Differenza',f'Previsti {exp}, registrati {n}. Chiudere comunque?'):return
   note=simpledialog.askstring('Nota','Motivo della differenza') or ''
  db.execute('UPDATE bags SET closed=?,note=? WHERE id=?',(now(),note,self.bag)); db.commit(); self.free()
 def add(self,manual=None):
  raw=self.scan.get().strip() if manual is None else manual[0]; self.scan.set(''); t,c,n,a,cod=parse(raw,self.courier.get())
  if manual:n,a,cod=manual[1:]
  if not re.fullmatch(r'[A-Z0-9][A-Z0-9._-]{2,79}',t): self.status.set('Codice non valido'); self.r.bell(); return
  if db.execute('SELECT 1 FROM parcels WHERE tracking=? AND movement=? AND substr(stamp,1,10)=?',(t,self.move.get(),now()[:10])).fetchone(): self.status.set('DUPLICATO: '+t); self.r.bell(); return
  db.execute('INSERT INTO parcels(tracking,courier,movement,bag,stamp,name,address,cod,raw,note) VALUES(?,?,?,?,?,?,?,?,?,?)',(t,c,self.move.get(),self.bag,now(),n,a,cod,raw,'')); db.commit(); self.status.set('Registrato: '+t); self.r.bell(); self.refresh(); self.entry.focus_set()
 def manual(self):
  t=simpledialog.askstring('Manuale','Tracking');
  if not t:return
  self.add((t,simpledialog.askstring('Manuale','Nominativo (facoltativo)') or '',simpledialog.askstring('Manuale','Indirizzo (facoltativo)') or '',simpledialog.askstring('Manuale','Contrassegno (facoltativo)') or ''))
 def refresh(self):
  self.tree.delete(*self.tree.get_children()); q='SELECT p.id,p.tracking,p.courier,p.movement,coalesce(b.seal,\'\'),p.stamp,p.name,p.address,p.cod FROM parcels p LEFT JOIN bags b ON p.bag=b.id WHERE 1=1'; args=[]
  if self.bag:q+=' AND p.bag=?'; args.append(self.bag)
  elif self.day.get():q+=' AND substr(p.stamp,1,10)=?'; args.append(self.day.get())
  if self.query.get():q+=' AND (p.tracking LIKE ? OR b.seal LIKE ?)'; args.extend(['%'+self.query.get()+'%']*2)
  for row in db.execute(q+' ORDER BY p.id DESC',args):self.tree.insert('','end',iid=str(row[0]),values=row[1:])
  if self.bag:
   seal,exp=db.execute('SELECT seal,expected FROM bags WHERE id=?',(self.bag,)).fetchone(); n=db.execute('SELECT count(*) FROM parcels WHERE bag=?',(self.bag,)).fetchone()[0]; self.count.set(f'BAG {seal} | Previsti {exp} | Scansionati {n} | Mancanti {max(0,exp-n)} | Eccedenza {max(0,n-exp)}')
  else:self.count.set(f'Scansione libera / Archivio • {len(self.tree.get_children())} registrazioni visibili')
 def delete(self):
  ids=self.tree.selection();
  if ids and messagebox.askyesno('Elimina',f'Eliminare {len(ids)} registrazioni?'):
   db.executemany('DELETE FROM parcels WHERE id=?',[(i,) for i in ids]); db.commit(); self.refresh()
 def backup(self):
  f=filedialog.asksaveasfilename(defaultextension='.sqlite');
  if f:
   dest=sqlite3.connect(f); db.backup(dest); dest.close(); messagebox.showinfo('Backup','Backup salvato')
 def export(self,xlsx):
  ids=self.tree.selection() or self.tree.get_children(); rows=[self.tree.item(i,'values') for i in ids];
  if not rows:return
  f=filedialog.asksaveasfilename(defaultextension='.xlsx' if xlsx else '.pdf');
  if not f:return
  headers=['Tracking','Corriere','Movimento','Sigillo','Data e ora','Nome','Indirizzo','COD']; bags=db.execute('SELECT id,seal,expected,movement FROM bags WHERE id IN (SELECT DISTINCT bag FROM parcels WHERE id IN ('+','.join('?' for _ in ids)+'))',ids).fetchall()
  if xlsx:
   w=Workbook(); s=w.active;s.title='Spedizioni';s.append(headers)
   for row in rows:s.append(list(row))
   for cell in s[1]:cell.font=Font(bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='172D49')
   for col in s.columns:s.column_dimensions[col[0].column_letter].width=min(55,max(14,max(len(str(c.value or '')) for c in col)+2))
   s.freeze_panes='A2';s.auto_filter.ref=s.dimensions; b=w.create_sheet('BAG');b.append(['Sigillo','Movimento','Previsti','Scansionati totali','Mancanti','Eccedenza'])
   for bid,seal,exp,m in bags:
    n=db.execute('SELECT count(*) FROM parcels WHERE bag=?',(bid,)).fetchone()[0];b.append([seal,m,exp,n,max(0,exp-n),max(0,n-exp)])
   w.save(f)
  else:
   st=getSampleStyleSheet(); story=[PDFImage(str(ASSET),width=130,height=55,kind='proportional'),Paragraph('Distinta spedizioni – CiFil Desktop',st['Title']),Paragraph(f'{now()} | Spedizioni selezionate: {len(rows)}',st['Normal']),Spacer(1,12)]
   for bid,seal,exp,m in bags:
    n=db.execute('SELECT count(*) FROM parcels WHERE bag=?',(bid,)).fetchone()[0];story.extend([Paragraph(escape(f'BAG {seal} – {m} | Previsti {exp} | Scansionati totali {n} | Mancanti {max(0,exp-n)} | Eccedenza {max(0,n-exp)}'),st['Normal']),*pdf_barcode(seal),Spacer(1,12)])
   for t,c,m,seal,stamp,name,address,cod in rows:
    story.append(Table([[pdf_barcode(t),Paragraph(escape(f'{c} | {m} | {stamp} | BAG {seal}'),st['Normal'])]],colWidths=[245,260],style=[('VALIGN',(0,0),(-1,-1),'MIDDLE'),('TOPPADDING',(0,0),(-1,-1),7),('BOTTOMPADDING',(0,0),(-1,-1),7),('LINEBELOW',(0,0),(-1,-1),.3,colors.lightgrey)]))
   SimpleDocTemplate(f,pagesize=A4,leftMargin=36,rightMargin=36,topMargin=36,bottomMargin=36).build(story)
  messagebox.showinfo('Esportazione','File salvato')
if __name__=='__main__':
 r=tk.Tk(); App(r); r.mainloop()
