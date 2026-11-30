import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from collections import defaultdict
from io import BytesIO
import re, os, tempfile
from PIL import Image, ImageOps, ImageTk
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

EXT = {'.jpg','.jpeg','.png','.bmp','.tif','.tiff','.webp'}
NONE = 'なし'
def natural(s):
    return tuple((0,int(x)) if x.isdigit() else (1,x.casefold()) for x in re.split(r'(\d+)',str(s)))

def discover(root):
    return sorted((p for p in root.rglob('*') if p.is_file() and p.suffix.lower() in EXT),key=lambda p:natural(p.relative_to(root)))

def dimension(p,root,field):
    if field == NONE: return ''
    if field == 'ファイル名': return p.stem
    if field.startswith('ファイル名・'):
        i=int(field.split('・')[1].replace('桁目',''))-1
        return p.stem[i] if i<len(p.stem) else '未分類'
    parts=p.relative_to(root).parts[:-1]
    i=int(field.replace('階層',''))-1
    return parts[i] if i<len(parts) else '未分類'

def plan(paths,root,sheet,row,col,n,maps=None):
    maps=maps or {}
    def label(axis,key): return maps.get(axis,{}).get(key,key)
    groups=defaultdict(list)
    for p in paths: groups[dimension(p,root,sheet) or '写真'].append(p)
    result={}
    for name,items in groups.items():
        if row==col==NONE:
            result[name]=[(i//n,i%n,p,'','') for i,p in enumerate(items)]
            continue
        cells=defaultdict(list)
        for p in items: cells[(dimension(p,root,row),dimension(p,root,col))].append(p)
        rs=sorted({k[0] for k in cells},key=natural)
        cs=sorted({k[1] for k in cells},key=natural)
        entries=[]; offset=0
        for r in rs:
            count=max(len(cells[r,c]) for c in cs)
            for j,c in enumerate(cs):
                for k,p in enumerate(cells[r,c]): entries.append((offset+k,j,p,label('row',r),label('col',c)))
            offset+=count
        result[label('sheet',name)]=entries
    return result

def thumbnail(p,w,h,quality=85):
    with Image.open(p) as im:
        im=ImageOps.exif_transpose(im).convert('RGB')
        im.thumbnail((w,h),Image.Resampling.LANCZOS)
        return im.copy()

def embedded_image(p,w,h,q,original):
    with Image.open(p) as source:
        im=ImageOps.exif_transpose(source)
        scale=min(1,w/im.width,h/im.height)
        dw=max(1,round(im.width*scale)); dh=max(1,round(im.height*scale))
        if not original:
            im=im.convert('RGB')
            im.thumbnail((w,h),Image.Resampling.LANCZOS)
            dw,dh=im.size
        stream=BytesIO()
        if original:
            if source.format in ('JPEG','PNG') and source.getexif().get(274,1)==1:
                stream.write(p.read_bytes())
            else:
                im.convert('RGBA' if 'A' in im.getbands() else 'RGB').save(stream,'PNG')
        else:
            im.save(stream,'JPEG',quality=q)
        stream.seek(0)
        return stream,dw,dh

def export(layout,target,w,h,desc,quality,show_names,titles=None,original=False):
    titles=titles or ('','')
    wb=Workbook(); wb.remove(wb.active)
    errors=[]; used=set(); count=0
    for name,entries in layout.items():
        base=re.sub(r'[\\/*?:\[\]]','_',name).strip("'")[:31] or '写真'
        title=base; i=2
        while title.casefold() in used:
            suffix=f'_{i}'; title=base[:31-len(suffix)]+suffix; i+=1
        used.add(title.casefold()); ws=wb.create_sheet(title)
        ws.sheet_view.zoomScale=85
        ws.sheet_view.showGridLines=False
        stride=2+int(show_names)
        if max(r for r,c,p,a,b in entries)*stride+stride+1>1048576 or max(c for r,c,p,a,b in entries)+2>16384:
            raise ValueError('Excelの行列上限を超えています')
        edge=Side(style='thin',color='D0D7DE')
        ws.column_dimensions['A'].width=24
        ws.cell(1,1,' / '.join(t for t in titles if t))
        for r,c,p,a,b in entries:
            x=c+2; y=2+r*stride
            ws.column_dimensions[get_column_letter(x)].width=(w+12)/7
            ws.row_dimensions[y].height=(h+8)*.75
            ws.cell(y,1,a); ws.cell(1,x,b)
            note=ws.cell(y+stride-1,x)
            note.fill=PatternFill('solid',fgColor='F1F5F9')
            note.border=Border(left=edge,right=edge,top=edge,bottom=edge)
            note.alignment=Alignment(wrap_text=True,vertical='top')
            ws.row_dimensions[y+stride-1].height=desc*.75
            if show_names:
                label=ws.cell(y+1,x,p.name); label.data_type='s'
                label.alignment=Alignment(horizontal='center',wrap_text=True)
                ws.row_dimensions[y+1].height=30
            try:
                stream,dw,dh=embedded_image(p,w,h,quality,original)
                pic=XLImage(stream); pic.width=dw; pic.height=dh; ws.add_image(pic,ws.cell(y,x).coordinate); count+=1
            except Exception as e:
                errors.append(f'{p.name}: {e}'); ws.cell(y,x,'画像読込エラー')
        for cell in ws[1]:
            if cell.value is not None: cell.data_type='s'
            cell.fill=PatternFill('solid',fgColor='DDEBE3')
        for cell in ws['A']:
            if cell.value is not None: cell.data_type='s'
        ws.freeze_panes='B2'
    if not wb.worksheets: raise ValueError('画像がありません')
    fd,tmp=tempfile.mkstemp(suffix='.xlsx',dir=Path(target).parent); os.close(fd)
    try:
        wb.save(tmp); os.replace(tmp,target)
    finally:
        if os.path.exists(tmp): os.unlink(tmp)
    return count,errors

class App:
    def __init__(self,root):
        self.root=root; root.title('画像整理・Excel出力ツール'); root.geometry('1100x750')
        self.folder=None; self.paths=[]; self.photos=[]; self.maps={}; self.titles={}; self.mapping_fields={}
        bar=ttk.Frame(root,padding=8); bar.pack(fill='x')
        ttk.Button(bar,text='フォルダ選択',command=self.choose).pack(side='left')
        self.status=tk.StringVar(value='フォルダを選択してください')
        ttk.Label(bar,textvariable=self.status).pack(side='left',padx=8)
        settings=ttk.Frame(root,padding=8); settings.pack(fill='x')
        self.fields=[]; self.boxes=[]
        for title in ['シート分割','行見出し','列見出し']:
            ttk.Label(settings,text=title).pack(side='left')
            v=tk.StringVar(value=NONE); self.fields.append(v)
            box=ttk.Combobox(settings,textvariable=v,values=[NONE,'ファイル名'],state='readonly',width=12)
            box.pack(side='left',padx=5); self.boxes.append(box)
        sizes=ttk.Frame(root,padding=8); sizes.pack(fill='x')
        self.values=[]
        for label,default,lo,hi in [('列数',4,1,20),('幅(px)',280,80,800),('高さ(px)',200,80,500),('説明欄(px)',60,20,400),('JPEG品質',85,30,95)]:
            ttk.Label(sizes,text=label).pack(side='left')
            v=tk.StringVar(value=str(default)); self.values.append((v,lo,hi))
            ttk.Spinbox(sizes,from_=lo,to=hi,textvariable=v,width=5).pack(side='left',padx=4)
        self.names=tk.BooleanVar(value=True)
        self.original=tk.BooleanVar(value=True)
        ttk.Checkbutton(bar,text='元の解像度を保持',variable=self.original).pack(side='right')
        ttk.Checkbutton(sizes,text='ファイル名',variable=self.names).pack(side='left')
        buttons=ttk.Frame(root,padding=8); buttons.pack(fill='x')
        ttk.Button(buttons,text='条件マッピング',command=self.mapping).pack(side='left',padx=5)
        ttk.Button(buttons,text='プレビュー更新',command=self.preview).pack(side='left')
        ttk.Button(buttons,text='Excel出力',command=self.save).pack(side='right')
        area=ttk.Frame(root); area.pack(fill='both',expand=True)
        self.canvas=tk.Canvas(area); self.canvas.grid(row=0,column=0,sticky='nsew')
        for orient,cmd,row,col in [('vertical',self.canvas.yview,0,1),('horizontal',self.canvas.xview,1,0)]:
            sb=ttk.Scrollbar(area,orient=orient,command=cmd); sb.grid(row=row,column=col,sticky='ns' if orient=='vertical' else 'ew')
            self.canvas.configure(**{('y' if orient=='vertical' else 'x')+'scrollcommand':sb.set})
        area.rowconfigure(0,weight=1); area.columnconfigure(0,weight=1)
        self.inner=ttk.Frame(self.canvas); self.canvas.create_window((0,0),window=self.inner,anchor='nw')
        self.inner.bind('<Configure>',lambda e:self.canvas.configure(scrollregion=self.canvas.bbox('all')))
    def choose(self):
        path=filedialog.askdirectory()
        if not path:return
        self.folder=Path(path); self.paths=discover(self.folder); self.maps={}; self.titles={}; self.mapping_fields={}
        depth=max((len(p.relative_to(self.folder).parts)-1 for p in self.paths),default=0)
        options=[NONE,'ファイル名']+[f'ファイル名・{i+1}桁目' for i in range(min(12,max((len(p.stem) for p in self.paths),default=0)))]+[f'階層{i+1}' for i in range(depth)]
        for box,v in zip(self.boxes,self.fields):
            box.configure(values=options)
            if v.get() not in options:v.set(NONE)
        self.status.set(f'{len(self.paths)} 枚 | {self.folder.name}')
        self.preview()
    def mapping(self):
        if not self.paths:
            messagebox.showerror('設定','画像フォルダを選択してください'); return
        win=tk.Toplevel(self.root); win.title('条件マッピング'); win.geometry('700x560'); win.transient(self.root)
        ttk.Label(win,text='行・列・シートの分類方法を選択してから、コードに対応する実際の条件を入力してください。',wraplength=650).pack(padx=10,pady=10)
        notebook=ttk.Notebook(win); notebook.pack(fill='both',expand=True,padx=10)
        pending={}
        for axis,title,var in zip(('sheet','row','col'),('シート','行','列'),self.fields):
            field=var.get(); tab=ttk.Frame(notebook); notebook.add(tab,text=title)
            if field==NONE:
                ttk.Label(tab,text='分類方法が「なし」です').pack(pady=20); continue
            tv=tk.StringVar(value=self.titles.get(axis,'') if self.mapping_fields.get(axis)==field else '')
            top=ttk.Frame(tab); top.pack(fill='x',pady=5)
            ttk.Label(top,text='条件名').pack(side='left'); ttk.Entry(top,textvariable=tv).pack(side='left',fill='x',expand=True)
            canvas=tk.Canvas(tab); sb=ttk.Scrollbar(tab,orient='vertical',command=canvas.yview); canvas.configure(yscrollcommand=sb.set)
            sb.pack(side='right',fill='y'); canvas.pack(fill='both',expand=True)
            inner=ttk.Frame(canvas); canvas.create_window((0,0),window=inner,anchor='nw'); inner.bind('<Configure>',lambda e,c=canvas:c.configure(scrollregion=c.bbox('all')))
            entries={}
            for i,key in enumerate(sorted({dimension(p,self.folder,field) for p in self.paths},key=natural)):
                ttk.Label(inner,text=key,width=18).grid(row=i,column=0,padx=5,pady=3)
                v=tk.StringVar(value=self.maps.get(axis,{}).get(key,key) if self.mapping_fields.get(axis)==field else key)
                ttk.Entry(inner,textvariable=v,width=45).grid(row=i,column=1,padx=5,pady=3); entries[key]=v
            pending[axis]=(field,tv,entries)
        def apply():
            for axis,(field,tv,entries) in pending.items():
                labels=[v.get().strip() or k for k,v in entries.items()]
                if len(set(labels))!=len(labels):
                    messagebox.showerror('設定','同じ条件名が重複しています',parent=win); return
            for axis,(field,tv,entries) in pending.items():
                self.maps[axis]={k:v.get().strip() or k for k,v in entries.items()}
                self.titles[axis]=tv.get().strip(); self.mapping_fields[axis]=field
            win.destroy(); self.preview()
        ttk.Button(win,text='適用・プレビュー更新',command=apply).pack(pady=10)
    def active_maps(self):
        return {axis:self.maps.get(axis,{}) for axis,v in zip(('sheet','row','col'),self.fields) if self.mapping_fields.get(axis)==v.get()}
    def active_titles(self):
        return tuple(self.titles.get(axis,'') if self.mapping_fields.get(axis)==v.get() else '' for axis,v in zip(('row','col'),self.fields[1:]))
    def config(self):
        if not self.paths:raise ValueError('画像フォルダを選択してください')
        vals=[int(v.get()) for v,lo,hi in self.values]
        if any(not lo<=x<=hi for x,(v,lo,hi) in zip(vals,self.values)):raise ValueError('設定値が範囲外です')
        n,w,h,d,q=vals
        return plan(self.paths,self.folder,*(v.get() for v in self.fields),n,self.active_maps()),w,h,d,q
    def preview(self):
        try: layout,w,h,d,q=self.config()
        except Exception as e:messagebox.showerror('設定',str(e));return
        for child in self.inner.winfo_children():child.destroy()
        self.photos=[]
        for name,entries in layout.items():
            frame=ttk.LabelFrame(self.inner,text=name,padding=5); frame.pack(anchor='nw',pady=5)
            ttk.Label(frame,text=' / '.join(t for t in self.active_titles() if t)).grid(row=0,column=0)
            for r,c,p,a,b in entries:
                ttk.Label(frame,text=b).grid(row=0,column=c+1)
                ttk.Label(frame,text=a).grid(row=r+1,column=0)
                tile=ttk.Frame(frame,padding=3,relief='solid'); tile.grid(row=r+1,column=c+1,sticky='nsew')
                try:
                    im=thumbnail(p,w,h); photo=ImageTk.PhotoImage(im); self.photos.append(photo)
                    ttk.Label(tile,image=photo).pack()
                except Exception:ttk.Label(tile,text='画像読込エラー').pack()
                if self.names.get():ttk.Label(tile,text=p.name).pack()
                tk.Label(tile,text='説明・備考',bg='#f1f5f9',width=max(10,w//10),height=max(1,d//20)).pack(fill='x')
    def save(self):
        try:layout,w,h,d,q=self.config()
        except Exception as e:messagebox.showerror('設定',str(e));return
        target=filedialog.asksaveasfilename(defaultextension='.xlsx',filetypes=[('Excel','*.xlsx')])
        if not target:return
        try:
            count,errors=export(layout,target,w,h,d,q,self.names.get(),self.active_titles(),original=self.original.get())
            messagebox.showinfo('出力結果',f'{count} 枚を出力しました。\n'+ '\n'.join(errors))
        except Exception as e:messagebox.showerror('出力エラー',str(e))

if __name__=='__main__':
    root=tk.Tk(); App(root); root.mainloop()
