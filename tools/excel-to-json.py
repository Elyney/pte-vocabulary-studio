#!/usr/bin/env python3
"""PTE vocabulary bank v1 converter. Python 3.9+, standard library only.
Usage: python PTE_Excel转词库.py words.xlsx [output.json]
Double click with no arguments to choose a workbook (Tk, when installed).
"""
import sys, json, re, zipfile, posixpath
from pathlib import Path
from xml.etree import ElementTree as ET

FIELDS='category w z p ipa ex exzh note group tier alt past participle number source id page num'.split()
ALIASES={'词库分类':'category','分类':'category','词库':'category','英文':'w','单词':'w','英文单词':'w','word':'w','中文':'z','中文释义':'z','释义':'z','meaning':'z','词性':'p','音标':'ipa','英文例句':'ex','例句':'ex','例句翻译':'exzh','例句中文':'exzh','备注':'note','组别':'group','分组':'group','优先级':'tier','美式拼写':'alt','过去式':'past','过去分词':'participle','数字':'number','来源':'source','题号':'id','页码':'page','序号':'num'}
RESERVED={'__proto__','prototype','constructor','错词复习'}
def nodes(e,name): return [x for x in e.iter() if x.tag.rsplit('}',1)[-1]==name]
def txt(e,name): return ''.join(x.text or '' for x in nodes(e,name))
def header(v):
    v=v.strip().lower(); return ALIASES.get(v,v)
def read_rows(path):
    if path.suffix.lower()!='.xlsx': raise ValueError('请选择 .xlsx 文件；旧 .xls 请先另存为 .xlsx。')
    with zipfile.ZipFile(path) as z:
        def xml(name):
            if z.getinfo(name).file_size>80*1024*1024: raise ValueError('工作表解压后超过 80MB')
            raw=z.read(name)
            if b'<!DOCTYPE' in raw.upper(): raise ValueError('不支持 DTD')
            return ET.fromstring(raw)
        sheets=nodes(xml('xl/workbook.xml'),'sheet')
        if not sheets: raise ValueError('没有工作表')
        sheet=next((s for s in sheets if s.get('name')=='词库'),sheets[0]); rid=next((v for k,v in sheet.attrib.items() if k.rsplit('}',1)[-1]=='id'),None)
        rel=next((r for r in nodes(xml('xl/_rels/workbook.xml.rels'),'Relationship') if r.get('Id')==rid),None)
        if rel is None or rel.get('TargetMode')=='External': raise ValueError('找不到词库工作表')
        target=rel.get('Target'); target=target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
        shared=[txt(s,'t') for s in nodes(xml('xl/sharedStrings.xml'),'si')] if 'xl/sharedStrings.xml' in z.namelist() else []
        for row in nodes(xml(target),'row'):
            cells={}
            for c in nodes(row,'c'):
                m=re.match(r'^([A-Z]+)\d+$',c.get('r',''))
                if not m: continue
                col=0
                for ch in m.group(1): col=col*26+ord(ch)-64
                if col>200: continue
                ty=c.get('t'); value=txt(c,'v')
                if ty=='s': value=shared[int(value)] if value else ''
                elif ty=='inlineStr': value=txt(c,'t')
                elif ty=='e': raise ValueError('Excel 含错误单元格 '+c.get('r',''))
                cells[col-1]=value
            if cells and any(v.strip() for v in cells.values()): yield row.get('r','?'),[cells.get(i,'') for i in range(max(cells)+1)]
def convert(src):
    rows=iter(read_rows(src)); first=next(rows,None)
    if not first: raise ValueError('词库工作表为空')
    head=[header(x) for x in first[1]]
    if not {'category','w','z'}<=set(head): raise ValueError('第一行必须包含 category、w、z（或词库分类、英文、中文释义）')
    nonempty=[h for h in head if h]
    if len(nonempty)!=len(set(nonempty)): raise ValueError('存在重复表头')
    categories={}; count=0
    for n,cells in rows:
        try:
            x={k:v.strip() for k,v in zip(head,cells) if k in FIELDS and v.strip()}; cat=x.pop('category','')
            if not cat or len(cat)>80 or cat in RESERVED: raise ValueError('无效词库分类')
            if not x.get('w') or not x.get('z'): raise ValueError('英文和中文释义不能为空')
            if any(len(v)>30000 for v in x.values()): raise ValueError('字段过长')
            if 'past' in x or 'participle' in x:
                x['forms']=[x.pop('past',''),x.pop('participle','')]
                if not all(x['forms']): raise ValueError('过去式和过去分词必须同时填写')
            if cat=='不规则动词' and not x.get('forms'): raise ValueError('不规则动词必须填写过去式和过去分词')
            if cat=='英美拼写' and not x.get('alt'): raise ValueError('英美拼写必须填写美式拼写')
            if cat=='DI 数字读法' and not x.get('number'): raise ValueError('DI 数字读法必须填写数字')
            if x.get('id') and (not re.fullmatch(r'[-a-zA-Z0-9_]{1,100}',x['id']) or x['id'] in RESERVED): raise ValueError('不合法的 ID')
            for k in ('group','page','num'):
                if k in x:
                    v=float(x[k]);
                    if not v.is_integer() or not 0<=v<=1000000: raise ValueError(k+' 必须是非负整数')
                    x[k]=int(v)
            x['group']=x.get('group') or 1
            for k in ('p','ipa','ex','tier'): x.setdefault(k,'')
            categories.setdefault(cat,[]).append(x); count+=1
            if count>150000: raise ValueError('单文件超过 150000 条上限')
        except Exception as e: raise ValueError(f'Excel 第 {n} 行：{e}') from e
    if not count: raise ValueError('没有词汇记录')
    return {'format':'pte-vocab-bank','version':1,'categories':categories},count

def main():
    gui=False; root=None
    try:
        if len(sys.argv)>1: src=Path(sys.argv[1]); dst=Path(sys.argv[2]) if len(sys.argv)>2 else src.with_name(src.stem+'_词库.json')
        else:
            import tkinter as tk
            from tkinter import filedialog,messagebox
            root=tk.Tk();root.withdraw();gui=True
            name=filedialog.askopenfilename(title='选择 Excel 词库',filetypes=[('Excel .xlsx','*.xlsx')]);
            if not name:return 0
            src=Path(name); dst=src.with_name(src.stem+'_词库.json')
            if dst.exists() and not messagebox.askyesno('覆盖确认',f'{dst.name} 已存在，是否覆盖？'):return 0
        bank,count=convert(src)
        if src.resolve()==dst.resolve(): raise ValueError('输出文件不能覆盖源 Excel')
        dst.write_text(json.dumps(bank,ensure_ascii=False,indent=2),encoding='utf-8')
        msg=f'已转换 {count} 条 / {len(bank["categories"])} 类：\n{dst}'
        print(msg)
        if gui: messagebox.showinfo('转换成功',msg)
        return 0
    except Exception as e:
        print('转换失败：'+str(e),file=sys.stderr)
        if gui: messagebox.showerror('转换失败',str(e))
        return 1
    finally:
        if root is not None:root.destroy()
if __name__=='__main__':sys.exit(main())
