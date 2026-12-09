import re, io, zipfile
from decimal import Decimal
from xml.etree import ElementTree as ET
import fitz

HEADERS=['FWO No.','Container No.','외포장단위','QTY(외포장단위수량)','HS Code','Total Weight(소수점2자리)','Total Volume(소수점3자리)','CUS CODE','BL No.','EORI No.']

def extract(data):
    with fitz.open(stream=data,filetype='pdf') as doc:
        text='\n'.join(page.get_text(sort=True) for page in doc)
    ids=set(re.findall(r'\bGLVSKR\d+\b',text))
    if len(ids)!=1: raise ValueError('GLVSKR HBL 번호 확인 필요')
    bl=ids.pop()
    hs=re.search(r'HS\s*CODE\s*:?\s*([\d.,; /]+)',text,re.I)
    codes=list(dict.fromkeys(c.replace('.','') for c in re.findall(r'\b\d{4}\.?\d{2}\b',hs.group(1)))) if hs else []
    pattern=r'\b([A-Z]{4}\d{7})\s+([A-Z0-9-]+)\s+([\d,]+)\s+[A-Z]{2,}\s+([\d,.]+)\s+KGS?\s+([\d,.]+)\s+CBM'
    rows=[]; seen=set()
    for c,seal,q,w,v in re.findall(pattern,text,re.I):
        if c in seen: raise ValueError('중복 컨테이너: '+c)
        seen.add(c)
        rows.append(['',c,'GT',int(q.replace(',','')),'',float(w.replace(',','')),float(v.replace(',','')),'',bl,''])
    if not rows:
        single=re.findall(r'\b([A-Z]{4}\d{7})/([A-Z0-9]+)',text)
        mq=re.search(r'([\d,]+)\s+[A-Z]{2,}\s+SHIPPER',text,re.I)
        mw=re.search(r'([\d,.]+)\s+KGS\b',text,re.I)
        mv=re.search(r'([\d,.]+)\s+CBM\b',text,re.I)
        if len(single)==1 and mq and mw and mv:
            c,seal=single[0]; seen.add(c)
            rows.append(['',c,'GT',int(mq.group(1).replace(',','')),'',float(mw.group(1).replace(',','')),float(mv.group(1).replace(',','')),'',bl,''])
    if not rows: raise ValueError('컨테이너 상세행 추출 실패: PDF 양식 확인 필요')
    listed=set(re.findall(r'\b([A-Z]{4}\d{7})\s*/',text))
    warnings=[]
    if listed and listed!=seen: warnings.append('컨테이너 목록과 상세행 불일치')
    if not codes: warnings.append('HS CODE 추출 실패')
    if len(codes)>1: warnings.append('복수 HS CODE별 행 생성 및 동일 수치 반복: 실제 적입 및 수량·중량·용적 확인 필요')
    for i,pat in [(3,r'([\d,]+)\s+[A-Z]{2,}\s+SHIPPER'),(5,r'([\d,.]+)\s+KGS?'),(6,r'([\d,.]+)\s+CBM')]:
        m=re.search(pat,text,re.I)
        if m and sum(Decimal(str(r[i])) for r in rows)!=Decimal(m.group(1).replace(',','')): warnings.append(HEADERS[i]+' 합계 확인 필요')
    n=len(codes) or 1
    return [r[:3]+[r[3]/n]+[code]+[round(r[5]/n,2),round(r[6]/n,3)]+r[7:] for r in rows for code in (codes or [''])],warnings

def export(template,rows):
    # Patch only cell contents in original OOXML, retaining validation extensions and other sheets.
    import openpyxl
    wb=openpyxl.load_workbook(io.BytesIO(template))
    ws=wb['업로드양식']
    if [ws.cell(1,i).value for i in range(1,11)]!=HEADERS: raise ValueError('양식 헤더 불일치')
    if any(ws.cell(r,c).value is not None for r in range(2,ws.max_row+1) for c in range(1,11)): raise ValueError('빈 업로드양식을 사용하세요')
    from lxml import etree as X
    ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}; n='{'+ns['m']+'}'
    out=io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(template)) as src, zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as dst:
        book=X.fromstring(src.read('xl/workbook.xml')); rel=X.fromstring(src.read('xl/_rels/workbook.xml.rels'))
        sh=book.xpath('//m:sheet[@name="업로드양식"]',namespaces=ns)[0]; rid=sh.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'); target=next(x.get('Target') for x in rel if x.get('Id')==rid); path=target.lstrip('/') if target.startswith('/') else 'xl/'+target
        root=X.fromstring(src.read(path)); sd=root.find(n+'sheetData')
        for j,row in enumerate(rows,2):
            rr=sd.find(f'{n}row[@r="{j}"]')
            if rr is None: rr=X.SubElement(sd,n+'row',r=str(j))
            for i,val in enumerate(row):
                if val is None or val=='': continue
                col=chr(65+i); addr=col+str(j); cell=rr.find(f'{n}c[@r="{addr}"]')
                if cell is None:
                    cell=X.SubElement(rr,n+'c',r=addr); base=sd.find(f'{n}row[@r="2"]/{n}c[@r="{col}2"]');
                    if base is not None and base.get('s'): cell.set('s',base.get('s'))
                for child in list(cell): cell.remove(child)
                if isinstance(val,(int,float)): cell.attrib.pop('t',None); X.SubElement(cell,n+'v').text=str(val)
                else: cell.set('t','inlineStr'); X.SubElement(X.SubElement(cell,n+'is'),n+'t').text=str(val)
            rr[:]=sorted(rr,key=lambda c: c.get('r',''))
        dim=root.find(n+'dimension');
        if dim is not None: dim.set('ref',f'A1:L{max(ws.max_row,len(rows)+1)}')
        for item in src.infolist(): dst.writestr(item,X.tostring(root,encoding='UTF-8',xml_declaration=True) if item.filename==path else src.read(item.filename))
    return out.getvalue()
