import streamlit as st
import pdfplumber
import xml.etree.ElementTree as ET
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re, zipfile, io
from datetime import datetime
from netsuite import NetSuiteClient

# ─── PALETTE ──────────────────────────────────────────────────────────────────
NAVY='1F3864'; BLUE='2E75B6'; D_BLUE='1F4E79'; L_BLUE='D9E1F2'
L_GRAY='F5F5F5'; M_GRAY='D9D9D9'; WHITE='FFFFFF'
GREEN_B='E2EFDA'; GREEN_T='375623'
RED_B='FFE0E0';   RED_T='9C0006'
AMBER_B='FFF2CC'; AMBER_T='7F6000'
ORANGE='ED7D31';  TEAL='1F7860'; GOLD='BF8F00'
MATERIALITY = 100

# ─── EXCEL HELPERS ────────────────────────────────────────────────────────────
def _fill(c): return PatternFill(start_color=c,end_color=c,fill_type='solid')
def _font(bold=False,size=10,color='000000',italic=False):
    return Font(name='Calibri',bold=bold,size=size,color=color,italic=italic)
def _align(h='left',v='center',wrap=False):
    return Alignment(horizontal=h,vertical=v,wrap_text=wrap)
def _side(s='thin',c='D9D9D9'): return Side(style=s,color=c)
def _bdr(c='D9D9D9'):
    s=_side('thin',c); return Border(left=s,right=s,top=s,bottom=s)
def _thick(c=NAVY):
    t=_side('medium',c); n=_side('thin','E0E0E0')
    return Border(left=t,right=t,top=n,bottom=n)

def _w(ws,row,col,value=None,bold=False,size=10,fg='000000',bg=None,
       num_fmt=None,h='left',v='center',wrap=False,italic=False,bdr=True):
    c=ws.cell(row=row,column=col,value=value)
    c.font=_font(bold,size,fg,italic); c.alignment=_align(h,v,wrap)
    if bg: c.fill=_fill(bg)
    if num_fmt and value is not None: c.number_format=num_fmt
    if bdr: c.border=_bdr()
    return c

def _banner(ws,row,end_col,text,bg=NAVY,fg=WHITE,size=12,ht=22):
    ws.merge_cells(f'A{row}:{end_col}{row}')
    c=ws['A'+str(row)]; c.value=text; c.font=_font(True,size,fg)
    c.fill=_fill(bg); c.alignment=_align('center','center')
    ws.row_dimensions[row].height=ht; return c

# ─── PDF PARSERS ──────────────────────────────────────────────────────────────
def _amt(s): return float(re.sub(r'[,\s$]','',str(s)))

def _boa_data(t):
    ob=re.search(r'OPENING BALANCE\s+([\d,]+\.\d{2})',t)
    eb=re.search(r'ENDING BALANCE\s+([\d,]+\.\d{2})',t)
    ib=re.search(r'Account IBAN:\s*([A-Z0-9 ]+)',t)
    cr=re.search(r'C\s*u\s*r\s*r\s*e\s*n\s*c\s*y\s*:\s*(\w{3})',t)
    td=re.search(r'TOTAL VALUE OF DEBITS\s+([\d,]+\.\d{2})',t)
    tc=re.search(r'TOTAL VALUE OF CREDITS\s+([\d,]+\.\d{2})',t)
    nd=re.search(r'TOTAL DEBITS\s+(\d+)',t); nc=re.search(r'TOTAL CREDITS\s+(\d+)',t)
    txns=[{'date':'Summary','description':f"Total Debits ({nd.group(1) if nd else 0} items)",'amount':-_amt(td.group(1)) if td else 0,'balance':''},
          {'date':'Summary','description':f"Total Credits ({nc.group(1) if nc else 0} items)",'amount':_amt(tc.group(1)) if tc else 0,'balance':''}]
    return {'bank':'BOA','account':ib.group(1).strip() if ib else '','currency':cr.group(1) if cr else 'EUR',
            'opening_balance':_amt(ob.group(1)) if ob else None,'ending_balance':_amt(eb.group(1)) if eb else None,
            'transactions':txns,'note':'Individual BOA transaction lines omitted (complex multi-line format — see original PDF)'}

def _bmo_data(t):
    ac=re.search(r'ACCOUNT NUMBER:\s*([\d-]+)',t)
    pr=re.search(r'STATEMENT PERIOD\s+(\d{2}/\d{2}/\d{2})\s+TO\s+(\d{2}/\d{2}/\d{2})',t)
    pb=re.search(r'YOUR PREVIOUS BALANCE WAS\s+([\d,]+\.\d{2})',t)
    eb=re.search(r'YOUR ENDING BALANCE WAS\s+([\d,]+\.\d{2})',t)
    txns=[{'date':f'{m.group(1)} {m.group(2)}','description':m.group(3).strip(),'amount':_amt(m.group(4)),'balance':''}
          for m in re.finditer(r'^(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)\s+(\d+)\s+(.+?)\s+([\d,]+\.\d{2})\s*$',t,re.MULTILINE|re.IGNORECASE)]
    return {'bank':'BMO','account':ac.group(1) if ac else '','currency':'USD',
            'period':f"{pr.group(1)} to {pr.group(2)}" if pr else '',
            'opening_balance':_amt(pb.group(1)) if pb else None,'ending_balance':_amt(eb.group(1)) if eb else None,'transactions':txns,'note':''}

def _bnp_data(t):
    ac=re.search(r'Account\s+([\d-]+)',t); cr=re.search(r'Currency\s+([A-Z]{3})',t)
    pr=re.search(r'ACCOUNT STATEMENT\s+(\d{2}/\d{2}/\d{4})\s*-\s*(\d{2}/\d{2}/\d{4})',t)
    ob=re.findall(r'Opening balance # \d+ - ([\d,]+\.\d{2})',t)
    cb=re.findall(r'Closing balance # \d+ - ([\d,]+\.\d{2})',t)
    txns=[{'date':m.group(1),'description':m.group(3).strip(),'amount':float(m.group(4).replace(',','')),'balance':''}
          for m in re.finditer(r'^(\d{2}/\d{2}/\d{4})\s+(\d{2}/\d{2}/\d{4})\s+(.+?)\s+([-\d,]+\.\d{2})\s*-?\s*$',t,re.MULTILINE)]
    return {'bank':'BNP','account':ac.group(1) if ac else '','currency':cr.group(1) if cr else 'GBP',
            'period':f"{pr.group(1)} to {pr.group(2)}" if pr else '',
            'opening_balance':_amt(ob[0]) if ob else None,'ending_balance':_amt(cb[-1]) if cb else None,'transactions':txns,'note':''}

def _vnb_data(t):
    ac=re.search(r'Account Number\s+([\d]+)',t)
    pr=re.search(r'SUMMARY FOR THE PERIOD:\s*(\d{2}/\d{2}/\d{2}\s*-\s*\d{2}/\d{2}/\d{2})',t)
    bb=re.search(r'Beginning Balance\s+\$\s*([\d,]+\.\d{2})',t)
    eb=re.search(r'Ending Balance\s+\$\s*([\d,]+\.\d{2})',t)
    txns=[{'date':m.group(1),'description':m.group(2).strip(),
           'amount':float(m.group(3).replace('$','').replace(',','')),'balance':_amt(m.group(4))}
          for m in re.finditer(r'^(\d{2}/\d{2})\s+(.+?)\s+(-?\$[\d,]+\.\d{2})\s+\$([\d,]+\.\d{2})\s*$',t,re.MULTILINE)]
    return {'bank':'VNB','account':ac.group(1) if ac else '','currency':'USD',
            'period':pr.group(1) if pr else '','opening_balance':_amt(bb.group(1)) if bb else None,
            'ending_balance':_amt(eb.group(1)) if eb else None,'transactions':txns,'note':''}

def _td_closing_bal(t):
    # Find "Closing balance" or "Current balance" label, then take the LAST $ amount
    # within the next 300 chars — handles both single-line and two-column pdfplumber layouts
    m=re.search(r'(?:[Cc]losing|[Cc]urrent)\s+balance\s+as\s+of\s+\w+\s+\d+,\s+\d{4}',t)
    if m:
        amounts=re.findall(r'\$([\d,]+\.\d{2})',t[m.end():m.end()+300])
        return _amt(amounts[-1]) if amounts else None
    found=re.findall(r'(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d+,\s+\d{4}.+\$([\d,]+\.\d{2})\s*$',t,re.MULTILINE)
    return _amt(found[-1]) if found else None

def _td_data(t):
    cb_m=re.search(r'(?:[Cc]losing|[Cc]urrent)\s+balance\s+as\s+of\s+(\w+\s+\d+,\s+\d{4})',t)
    ob_m=re.search(r'[Oo]pening\s+balance\s+as\s+of\s+\w+\s+\d+,\s+\d{4}',t)
    ending=_td_closing_bal(t)
    # Opening balance: last $ amount within 300 chars of "Opening balance" label
    opening=None
    if ob_m:
        ob_amts=re.findall(r'\$([\d,]+\.\d{2})',t[ob_m.end():ob_m.end()+200])
        opening=_amt(ob_amts[0]) if ob_amts else None
    # Account: "0360 0360013177952" style or legacy 7-digit
    ac=re.search(r'(\d{4}\s+\d{10,})',t) or re.search(r'(\d{7})',t)
    # Currency: 3-letter code after any $ amount
    cr=re.search(r'\$[\d,]+\.\d{2}\s+([A-Z]{3})',t)
    currency=cr.group(1) if cr else 'USD'
    # Period
    pr=re.search(r'Filter:\s*(\w+\s+\d+,\s+\d{4})\s*-\s*(\w+\s+\d+,\s+\d{4})',t)
    period=f"{pr.group(1)} to {pr.group(2)}" if pr else (cb_m.group(1) if cb_m else '')
    # Transactions — Business Central: date  valuedate  ptccode  ref  description  amount
    MO=r'(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)'
    txns_new=[{'date':m.group(1),'description':m.group(2).strip(),
               'amount':float(m.group(3).replace('$','').replace(',','')),
               'balance':''}
              for m in re.finditer(rf'^({MO}\s+\d+,\s+\d{{4}})\s+{MO}\s+\d+,\s+\d{{4}}\s+\S+\s+\S+\s+(.+?)\s+(-?\$[\d,]+\.\d{{2}})\s*$',t,re.MULTILINE)]
    txns_old=[{'date':m.group(1),'description':m.group(2).strip(),'amount':_amt(m.group(3)),'balance':_amt(m.group(4))}
              for m in re.finditer(rf'^({MO}\s+\d+,\s+\d{{4}})\s+(.+?)\s+\$([\d,]+\.\d{{2}})\s+\$([\d,]+\.\d{{2}})\s*$',t,re.MULTILINE)]
    txns=txns_new if txns_new else txns_old
    note='TD Business Central statement' if cb_m else 'Online banking export — not an official bank statement'
    return {'bank':'TD','account':ac.group(1) if ac else '','currency':currency,
            'period':period,'opening_balance':opening,'ending_balance':ending,
            'transactions':txns,'note':note}

DATA_PARSERS={'BOA':_boa_data,'BMO':_bmo_data,'BNP':_bnp_data,'VNB':_vnb_data,'TD':_td_data}
PARSERS={'BOA':lambda t:_amt(re.search(r'ENDING BALANCE\s+([\d,]+\.\d{2})',t).group(1)) if re.search(r'ENDING BALANCE\s+([\d,]+\.\d{2})',t) else None,
         'BMO':lambda t:_amt(re.search(r'YOUR ENDING BALANCE WAS\s+([\d,]+\.\d{2})',t).group(1)) if re.search(r'YOUR ENDING BALANCE WAS\s+([\d,]+\.\d{2})',t) else None,
         'BNP':lambda t:_amt(re.findall(r'Closing balance\s*#\s*\d+\s*-\s*([\d,]+\.\d{2})',t)[-1]) if re.findall(r'Closing balance\s*#\s*\d+\s*-\s*([\d,]+\.\d{2})',t) else None,
         'VNB':lambda t:_amt(re.search(r'Ending Balance\s+\$?\s*([\d,]+\.\d{2})',t).group(1)) if re.search(r'Ending Balance\s+\$?\s*([\d,]+\.\d{2})',t) else None,
         'TD': lambda t:_td_closing_bal(t)}
BANKS=['BOA','BMO','BNP','VNB','TD']

def _auto_detect(t):
    if 'ENDING BALANCE' in t and ('BOFA' in t or 'Bank of America' in t): return 'BOA'
    if 'YOUR ENDING BALANCE WAS' in t: return 'BMO'
    if 'Closing balance #' in t and 'BNP' in t.upper(): return 'BNP'
    if 'Ending Balance' in t and ('Valley National' in t or 'BUSINESS DOMESTIC' in t): return 'VNB'
    if 'TD Business' in t or 'TD Bank' in t.upper(): return 'TD'
    return None

def name_from_filename(fname):
    name = fname.rsplit('.',1)[0]
    name = re.sub(r'\s*\(\d+\)\s*$','',name).strip()
    return name

def _period_end(bank_data):
    """Extract statement end date from bank_data as YYYY-MM-DD string."""
    period = bank_data.get('period', '')
    for pat, fmts in [
        (r'(?:to|–|-)\s*(\d{1,2}/\d{1,2}/\d{4})', ['%m/%d/%Y']),
        (r'(?:to|–|-)\s*(\d{1,2}/\d{1,2}/\d{2})',  ['%m/%d/%y']),
        (r'to\s+(\w+ \d+, \d{4})',                   ['%B %d, %Y']),
    ]:
        m = re.search(pat, period, re.IGNORECASE)
        if m:
            for fmt in fmts:
                try: return datetime.strptime(m.group(1).strip(), fmt).strftime('%Y-%m-%d')
                except: pass
    return datetime.now().strftime('%Y-%m-%d')

def extract_bank_data(pdf_bytes, bank_choice):
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        txt='\n'.join(p.extract_text() or '' for p in pdf.pages)
    bank=bank_choice if bank_choice!='Auto-detect' else _auto_detect(txt)
    if not bank: return None,"Could not auto-detect bank — please select manually."
    data=DATA_PARSERS[bank](txt) if bank in DATA_PARSERS else {}
    data['bank']=bank
    data['balance']=data.get('ending_balance') or (PARSERS[bank](txt) if bank in PARSERS else None)
    if data['balance'] is None: return None,f"Could not find ending balance in {bank} PDF."
    return data,''

# ─── NETSUITE PARSERS ─────────────────────────────────────────────────────────
_NS='urn:schemas-microsoft-com:office:spreadsheet'

def _read_xml(b):
    root=ET.fromstring(b.decode('utf-8',errors='replace')); rows=[]
    for ws in root.findall(f'{{{_NS}}}Worksheet'):
        t=ws.find(f'{{{_NS}}}Table')
        if t is None: continue
        for row in t.findall(f'{{{_NS}}}Row'):
            rd=[]
            for cell in row.findall(f'{{{_NS}}}Cell'):
                d=cell.find(f'{{{_NS}}}Data'); rd.append(d.text if d is not None else None)
            rows.append(rd)
        break
    return rows

def _read_xlsx(b,hints):
    wb=openpyxl.load_workbook(io.BytesIO(b),data_only=True)
    ws=next((wb[n] for n in hints if n in wb.sheetnames),wb.active)
    return [[c.value for c in row] for row in ws.iter_rows()]

def _get_rows(b,hints):
    sniff=b[:200]
    return _read_xml(b) if (b'<?xml' in sniff or b'<Workbook' in sniff) else _read_xlsx(b,hints)

def parse_rec_detail(b):
    rows=_get_rows(b,['Rec Detail','ReconciliationDetailParen','Sheet1'])
    name,as_of,bal='','',None
    for row in rows:
        if not row or row[0] is None: continue
        f=str(row[0]).strip()
        if 'Reconciliation Detail' in f: name=f
        if f.lower().startswith('as of'): as_of=f.replace('As of ','').replace('as of ','').strip()
        if f.lower().startswith('total as of') and len(row)>6 and row[6] is not None:
            try: bal=round(float(row[6]),2)
            except: pass
    return bal,as_of,name,rows

def parse_gl(b,as_of=''):
    rows=_get_rows(b,['LCGeneralLedgerIndividual','ValsoftGeneralLedgerIndiv','Sheet1'])
    cutoff=None
    m=re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})',as_of)
    if m:
        try: cutoff=datetime(int(m.group(1)),int(m.group(2)),int(m.group(3)))
        except: pass

    # Find "Amount (Foreign Currency)" column dynamically
    fc_col=None
    for row in rows:
        for ci,cell in enumerate(row):
            if cell and 'Amount (Foreign Currency)' in str(cell):
                fc_col=ci; break
        if fc_col is not None: break

    if fc_col is not None:
        total=0.0
        for row in rows:
            if len(row)<=fc_col or row[fc_col] is None: continue
            first=str(row[0]).strip() if row[0] else ''
            # Skip header/total/label rows
            if any(kw in first for kw in ('Amount (Foreign','Name','Total','Opening','Valsoft','General Ledger')): continue
            if cutoff and len(row)>1 and row[1]:
                dm=re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})',str(row[1]))
                if dm:
                    try:
                        if datetime(int(dm.group(1)),int(dm.group(2)),int(dm.group(3)))>cutoff: continue
                    except: pass
            try: total+=float(row[fc_col])
            except: pass
        return (round(total,2),'',rows)

    # Fallback: last value in column 21 (Balance)
    last=None
    for row in rows:
        if len(row)<22 or row[21] is None: continue
        if cutoff and len(row)>1 and row[1]:
            dm=re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})',str(row[1]))
            if dm:
                try:
                    if datetime(int(dm.group(1)),int(dm.group(2)),int(dm.group(3)))>cutoff: continue
                except: pass
        try: last=round(float(row[21]),2)
        except: pass
    return (last,'',rows) if last is not None else (None,"Could not find GL balance.",rows)

# ─── INVESTIGATION ────────────────────────────────────────────────────────────
def investigate(bank_bal,rec_bal,gl_bal,currency='',rec_rows=None):
    findings=[]; denom=bank_bal if bank_bal else 1
    unrec=0
    if rec_rows:
        for row in rec_rows:
            if row and row[0] and 'Unreconciled' in str(row[0]) and len(row)>6:
                try: unrec=round(float(row[6] or 0),2)
                except: pass
    for label,var in [('Bank Statement  vs  GL',round(bank_bal-gl_bal,2)),
                      ('Bank Statement  vs  Recon Report',round(bank_bal-rec_bal,2)),
                      ('GL  vs  Recon Report',round(gl_bal-rec_bal,2))]:
        pct=round(var/denom*100,4) if denom else 0
        if abs(var)<0.01:
            findings.append({'label':label,'var':var,'pct':pct,'status':'MATCH','causes':[],'suggestions':[]})
        elif abs(var)<MATERIALITY:
            findings.append({'label':label,'var':var,'pct':pct,'status':'NM',
                'causes':[f'Difference of {abs(var):,.2f} {currency} is below materiality threshold (${MATERIALITY:,})'],
                'suggestions':['No action required — variance is not material']})
        else:
            c,s=[],[]
            if var>0:
                c+=[f'Bank balance exceeds by {abs(var):,.2f} {currency}',
                    'Possible deposits in transit not yet posted in NetSuite',
                    'Possible bank credits (interest, reversals) not recorded in GL']
                s+=['Review bank deposits from the last 5 business days',
                    'Check for pending receipts or credit memos in NetSuite',
                    'Confirm all wire transfers received have been posted']
            else:
                c+=[f'GL/Recon exceeds bank by {abs(var):,.2f} {currency}',
                    'Possible outstanding checks or EFT payments not yet cleared',
                    'Possible GL entries posted after the bank statement cut-off']
                s+=['Review outstanding payments issued in the last 30 days',
                    'Check for voided payments that were re-issued',
                    'Verify wire transfers are fully settled and not in transit']
            if abs(unrec)>0.01:
                c.append(f'Unreconciled items in NetSuite Rec Detail: {unrec:,.2f} {currency}')
                s.append('Clear unreconciled items in the NetSuite bank reconciliation module')
            if currency and currency not in ('USD','CAD'):
                s.append(f'Check for FX rate differences ({currency} vs base currency)')
            findings.append({'label':label,'var':var,'pct':pct,'status':'VARIANCE','causes':c,'suggestions':s})
    return findings

# ─── EXCEL BUILDERS ───────────────────────────────────────────────────────────
def _summary_sheet(ws,account_name,company,subsidiary,as_of,
                   bank_bal,rec_bal,gl_bal,currency,findings):
    for col,w in [('A',36),('B',24),('C',22),('D',18)]: ws.column_dimensions[col].width=w

    # Top accent bar
    ws.merge_cells('A1:D1'); ws['A1'].fill=_fill(GOLD); ws.row_dimensions[1].height=4

    # Company name
    ws.merge_cells('A2:D2'); c=ws['A2']; c.value=company.upper()
    c.font=_font(True,18,NAVY); c.fill=_fill(WHITE); c.alignment=_align('center','center')
    ws.row_dimensions[2].height=34

    # Report subtitle
    ws.merge_cells('A3:D3'); c=ws['A3']; c.value='BANK RECONCILIATION REPORT'
    c.font=_font(False,11,BLUE,italic=True); c.fill=_fill(WHITE); c.alignment=_align('center','center')
    ws.row_dimensions[3].height=20

    # Bottom accent bar
    ws.merge_cells('A4:D4'); ws['A4'].fill=_fill(NAVY); ws.row_dimensions[4].height=3

    ws.row_dimensions[5].height=10  # spacer

    # Account metadata strip
    ws.merge_cells('A6:D6'); c=ws['A6']
    c.value=f'Account: {account_name}   |   Subsidiary: {subsidiary}   |   Period: {as_of}   |   Currency: {currency}'
    c.font=_font(False,9,WHITE); c.fill=_fill(D_BLUE); c.alignment=_align('center','center')
    ws.row_dimensions[6].height=16

    ws.row_dimensions[7].height=12  # spacer

    # ── Balance cards ────────────────────────────────────────────────────────
    _banner(ws,8,'D','  BALANCE SUMMARY',NAVY,WHITE,11,20)

    # Header row
    for col,lbl in enumerate(['Source','Ending Balance','Reference Tab',''],1):
        c=_w(ws,9,col,lbl,bold=True,size=9,fg=WHITE,bg=BLUE,h='center')
    ws.row_dimensions[9].height=16

    icons=['🏦','📋','📒']
    for i,(src,bal,ref,ic) in enumerate([
        ('Bank Statement', bank_bal, "→  'Bank Statement' tab", icons[0]),
        ('Recon Report',   rec_bal,  "→  'Rec Detail' tab",    icons[1]),
        ('GL Balance',     gl_bal,   "→  'General Ledger' tab", icons[2]),
    ],10):
        bg=L_GRAY if i%2==1 else WHITE
        _w(ws,i,1,f'{ic}  {src}',bold=True,size=10,bg=bg)
        c=_w(ws,i,2,bal,bold=True,size=12,fg=D_BLUE,bg=bg,num_fmt='#,##0.00',h='right')
        _w(ws,i,3,ref,size=9,fg='595959',bg=bg,italic=True)
        _w(ws,i,4,'✓',bold=True,size=13,fg=GREEN_T,bg=bg,h='center')
        ws.row_dimensions[i].height=22

    ws.row_dimensions[13].height=10

    # ── Status banner ────────────────────────────────────────────────────────
    _banner(ws,14,'D','  RECONCILIATION STATUS',NAVY,WHITE,11,20)
    all_ok=all(f['status'] in ('MATCH','NM') for f in findings)
    has_var=any(f['status']=='VARIANCE' for f in findings)
    if all_ok and not has_var:   st_txt,st_bg,st_fg='✓   FULLY RECONCILED  —  All balances are in agreement',GREEN_B,GREEN_T
    elif not has_var:             st_txt,st_bg,st_fg=f'⚠   IMMATERIAL DIFFERENCES ONLY  —  All variances below ${MATERIALITY:,}',AMBER_B,AMBER_T
    else:                         st_txt,st_bg,st_fg='✗   DISCREPANCY FOUND  —  Review the investigation section below',RED_B,RED_T

    ws.merge_cells('A15:D15')
    c=ws['A15']; c.value=st_txt; c.font=_font(True,12,st_fg)
    c.fill=_fill(st_bg); c.alignment=_align('center','center')
    s=_side('medium',st_fg); c.border=Border(left=s,right=s,top=s,bottom=s)
    ws.row_dimensions[15].height=28

    ws.row_dimensions[16].height=10

    # ── Variance table ───────────────────────────────────────────────────────
    _banner(ws,17,'D','  VARIANCE ANALYSIS',NAVY,WHITE,11,20)
    for col,lbl in enumerate(['Comparison','Variance Amount','% of Bank Balance','Status'],1):
        _w(ws,18,col,lbl,bold=True,size=9,fg=WHITE,bg=BLUE,h='center')
    ws.row_dimensions[18].height=16

    row=19
    for f in findings:
        if f['status']=='MATCH':  bg,fg,icon=GREEN_B,GREEN_T,'✓  No variance'
        elif f['status']=='NM':   bg,fg,icon=AMBER_B,AMBER_T,f'⚠  NM  (< ${MATERIALITY:,})'
        else:                     bg,fg,icon=RED_B,RED_T,'✗  Review required'
        _w(ws,row,1,f['label'],bg=bg,bold=True)
        _w(ws,row,2,f['var'],bg=bg,num_fmt='#,##0.00',h='right',fg=fg,bold=abs(f['var'])>=0.01)
        _w(ws,row,3,f['pct']/100,bg=bg,num_fmt='0.00%',h='center')
        _w(ws,row,4,icon,bg=bg,bold=True,fg=fg,h='center')
        ws.row_dimensions[row].height=18; row+=1

    ws.row_dimensions[row].height=10; row+=1

    # ── Investigation ────────────────────────────────────────────────────────
    var_f=[f for f in findings if f['status']=='VARIANCE']
    if var_f:
        _banner(ws,row,'D','  INVESTIGATION  &  SUGGESTED ACTIONS',ORANGE,WHITE,11,20); row+=1
        for f in var_f:
            ws.merge_cells(f'A{row}:D{row}')
            ws[f'A{row}'].value=f['label']; ws[f'A{row}'].font=_font(True,10,WHITE)
            ws[f'A{row}'].fill=_fill(D_BLUE); ws[f'A{row}'].alignment=_align('left','center')
            ws.row_dimensions[row].height=18; row+=1
            _w(ws,row,1,'Possible Causes:',bold=True,size=9,fg=AMBER_T,bg=AMBER_B); ws.row_dimensions[row].height=14; row+=1
            for cause in f['causes']:
                ws.merge_cells(f'A{row}:D{row}')
                c=ws[f'A{row}']; c.value=f'  •  {cause}'; c.font=_font(size=9)
                c.fill=_fill(AMBER_B); c.alignment=_align('left','center')
                ws.row_dimensions[row].height=14; row+=1
            _w(ws,row,1,'Suggested Actions:',bold=True,size=9,fg=RED_T,bg=RED_B); ws.row_dimensions[row].height=14; row+=1
            for sug in f['suggestions']:
                ws.merge_cells(f'A{row}:D{row}')
                c=ws[f'A{row}']; c.value=f'  →  {sug}'; c.font=_font(size=9)
                c.fill=_fill(RED_B); c.alignment=_align('left','center')
                ws.row_dimensions[row].height=14; row+=1
            row+=1

    # Bottom accent + footer
    ws.merge_cells(f'A{row}:D{row}'); ws[f'A{row}'].fill=_fill(GOLD); ws.row_dimensions[row].height=3; row+=1
    ws.merge_cells(f'A{row}:D{row}')
    c=ws[f'A{row}']
    c.value=f'Prepared for audit review   |   Generated: {datetime.now().strftime("%B %d, %Y")}   |   All figures in {currency}'
    c.font=_font(size=8,italic=True,color='888888'); c.fill=_fill(L_GRAY); c.alignment=_align('center','center')
    ws.row_dimensions[row].height=14

def _bank_sheet(ws,bank_data,as_of):
    bank=bank_data.get('bank',''); acct=bank_data.get('account','')
    curr=bank_data.get('currency',''); period=bank_data.get('period','') or as_of
    opening=bank_data.get('opening_balance'); ending=bank_data.get('ending_balance')
    txns=bank_data.get('transactions',[]); note=bank_data.get('note','')

    for col,w in [('A',18),('B',50),('C',18),('D',18)]: ws.column_dimensions[col].width=w

    ws.merge_cells('A1:D1'); ws['A1'].fill=_fill(GOLD); ws.row_dimensions[1].height=3
    _banner(ws,2,'D',f'BANK STATEMENT  —  {bank}',NAVY,WHITE,13,26)
    ws.merge_cells('A3:D3'); ws['A3'].fill=_fill(NAVY); ws.row_dimensions[3].height=3

    for i,(lbl,val) in enumerate([('Account Number:',acct),('Currency:',curr),('Period:',period)],4):
        ws.cell(i,1,lbl).font=_font(True,9); ws.cell(i,1).fill=_fill(L_BLUE)
        ws.cell(i,1).alignment=_align('right','center')
        ws.cell(i,2,val).font=_font(size=9); ws.row_dimensions[i].height=15

    if opening is not None:
        ws.merge_cells('A7:B7'); ws['A7'].value='Opening Balance'
        ws['A7'].font=_font(True,10,WHITE); ws['A7'].fill=_fill(TEAL); ws['A7'].alignment=_align('right','center')
        c=ws.cell(7,3,opening); c.number_format='#,##0.00'
        c.font=_font(True,10,WHITE); c.fill=_fill(TEAL); ws.row_dimensions[7].height=18

    row=9
    if txns:
        for col,h in enumerate(['Date','Description','Amount','Balance'],1):
            _w(ws,row,col,h,bold=True,size=9,fg=WHITE,bg=BLUE,h='center')
        ws.row_dimensions[row].height=16; ws.freeze_panes=f'A{row+1}'; row+=1
        for j,txn in enumerate(txns):
            bg=L_GRAY if j%2==0 else WHITE
            ws.cell(row,1,txn.get('date','')).fill=_fill(bg)
            ws.cell(row,2,txn.get('description','')).fill=_fill(bg)
            amt=txn.get('amount',''); ac=ws.cell(row,3,amt); ac.fill=_fill(bg)
            if isinstance(amt,(int,float)):
                ac.number_format='#,##0.00'; ac.font=_font(color=RED_T if amt<0 else GREEN_T)
            bal=txn.get('balance',''); bc=ws.cell(row,4,bal); bc.fill=_fill(bg)
            if isinstance(bal,(int,float)): bc.number_format='#,##0.00'
            ws.row_dimensions[row].height=14; row+=1

    row+=1
    ws.merge_cells(f'A{row}:B{row}')
    ws[f'A{row}'].value='Ending Balance  ✓  Ties to REC Summary'
    ws[f'A{row}'].font=_font(True,11,WHITE); ws[f'A{row}'].fill=_fill(NAVY)
    ws[f'A{row}'].alignment=_align('right','center')
    c=ws.cell(row,3,ending); c.number_format='#,##0.00'
    c.font=_font(True,11,WHITE); c.fill=_fill(NAVY); ws.row_dimensions[row].height=24

    if note:
        row+=2; ws.merge_cells(f'A{row}:D{row}')
        ws[f'A{row}'].value=f'ℹ  {note}'; ws[f'A{row}'].font=_font(size=8,italic=True,color='888888')

def _rec_detail_sheet(ws,rows,account_name):
    for col,w in [('A',8),('B',20),('C',14),('D',18),('E',30),('F',30),('G',16)]:
        ws.column_dimensions[col].width=w

    ws.merge_cells('A1:G1'); ws['A1'].fill=_fill(GOLD); ws.row_dimensions[1].height=3
    _banner(ws,2,'G',f'RECONCILIATION DETAIL  —  {account_name}',NAVY,WHITE,13,26)
    ws.merge_cells('A3:G3'); ws['A3'].fill=_fill(NAVY); ws.row_dimensions[3].height=3

    out=5; last_bal=None
    for row_data in rows:
        if not any(v is not None for v in row_data): continue
        vals=[str(v) if v is not None else '' for v in row_data[:7]]
        f=vals[0].strip()
        is_hdr=any(v.strip() in ('ID','Transaction Type','Date','Balance') for v in vals)
        is_tot=f.lower().startswith('total') or f.lower().startswith('current') or f.lower().startswith('reconcile') or f.lower().startswith('last rec') or f.lower().startswith('difference')
        is_section=f in ('Reconciled','Unreconciled','Cleared Checks and Payments') or (not any(vals[1:]) and f)

        for ci,val in enumerate(vals,1):
            c=ws.cell(out,ci)
            if is_hdr:
                c.value=val; c.font=_font(True,9,WHITE); c.fill=_fill(BLUE); c.alignment=_align('center','center')
            elif is_tot:
                c.font=_font(True,9,D_BLUE); c.fill=_fill(L_BLUE)
                if ci==7 and val:
                    try: c.value=float(val); c.number_format='#,##0.00'; last_bal=round(float(val),2)
                    except: c.value=val
                else: c.value=val
            elif is_section:
                c.value=val if ci==1 else ''; c.font=_font(True,9,WHITE); c.fill=_fill(D_BLUE)
            else:
                bg=L_GRAY if out%2==0 else WHITE; c.fill=_fill(bg); c.font=_font(size=9)
                if ci==7 and val:
                    try: c.value=float(val); c.number_format='#,##0.00'
                    except: c.value=val
                elif ci==3 and val and 'T00:00:00' in val:
                    c.value=val.split('T')[0]
                else: c.value=val
        if is_hdr: ws.freeze_panes=f'A{out+1}'
        ws.row_dimensions[out].height=15 if not is_hdr else 16
        out+=1

    out+=1
    ws.merge_cells(f'A{out}:F{out}')
    ws[f'A{out}'].value='Reconciled Balance  ✓  Ties to REC Summary'
    ws[f'A{out}'].font=_font(True,10,WHITE); ws[f'A{out}'].fill=_fill(NAVY)
    ws[f'A{out}'].alignment=_align('right','center')
    if last_bal is not None:
        c=ws.cell(out,7,last_bal); c.number_format='#,##0.00'
        c.font=_font(True,10,WHITE); c.fill=_fill(NAVY)
    ws.row_dimensions[out].height=22

def _gl_sheet(ws,rows,account_name):
    # Show key GL columns: Name, Date, DocNum, Memo, Debit, Credit, Balance
    SEL={0:('Account/Name',28),1:('Date',14),3:('Document #',14),
         4:('Memo',36),19:('Debit',14),20:('Credit',14),21:('Balance',16)}
    sel_idx=list(SEL.keys()); ncols=len(sel_idx); end=get_column_letter(ncols)

    for ci,(idx,(hdr,w)) in enumerate(SEL.items(),1):
        ws.column_dimensions[get_column_letter(ci)].width=w

    ws.merge_cells(f'A1:{end}1'); ws['A1'].fill=_fill(GOLD); ws.row_dimensions[1].height=3
    _banner(ws,2,end,f'GENERAL LEDGER  —  {account_name}',NAVY,WHITE,13,26)
    ws.merge_cells(f'A3:{end}3'); ws['A3'].fill=_fill(NAVY); ws.row_dimensions[3].height=3

    # Column headers
    for ci,idx in enumerate(sel_idx,1):
        c=ws.cell(5,ci,SEL[idx][0]); c.font=_font(True,9,WHITE); c.fill=_fill(BLUE)
        c.alignment=_align('center','center')
    ws.row_dimensions[5].height=16; ws.freeze_panes='A6'

    SKIP_VALS={'Valsoft Corporation Inc.','Valsoft General Ledger - Individual GL','Name (GL-style)',''}
    out=6; last_bal=None

    for row_data in rows:
        if not any(v is not None for v in row_data): continue
        first=str(row_data[0] if row_data else '').strip()
        if any(kw in first for kw in ('General Holding','From Dec','From Jan','Name (GL')): continue
        if first in SKIP_VALS: continue
        # Skip total/formula rows
        if len(row_data)>22 and row_data[22]=='Total': continue

        vals=[row_data[i] if i<len(row_data) else None for i in sel_idx]
        if not any(v for v in vals): continue

        bg=L_GRAY if out%2==0 else WHITE
        for ci,val in enumerate(vals,1):
            orig_idx=sel_idx[ci-1]
            c=ws.cell(out,ci); c.fill=_fill(bg); c.font=_font(size=9)
            if orig_idx in (19,20,21) and val is not None:
                try:
                    fval=float(val); c.value=fval; c.number_format='#,##0.00'
                    if orig_idx==19 and fval>0: c.font=_font(size=9,color=GREEN_T)
                    if orig_idx==20 and fval>0: c.font=_font(size=9,color=RED_T)
                    if orig_idx==21: last_bal=round(fval,2)
                except: c.value=val
            elif orig_idx==1 and val:
                raw=str(val); c.value=raw.split('T')[0] if 'T' in raw else raw
                c.alignment=_align('center')
            else:
                c.value=str(val) if val is not None else ''
        ws.row_dimensions[out].height=14; out+=1

    out+=1
    ws.merge_cells(f'A{out}:{get_column_letter(ncols-1)}{out}')
    ws[f'A{out}'].value='GL Ending Balance  ✓  Ties to REC Summary'
    ws[f'A{out}'].font=_font(True,10,WHITE); ws[f'A{out}'].fill=_fill(NAVY)
    ws[f'A{out}'].alignment=_align('right','center')
    if last_bal is not None:
        c=ws.cell(out,ncols,last_bal); c.number_format='#,##0.00'
        c.font=_font(True,11,WHITE); c.fill=_fill(NAVY)
    ws.row_dimensions[out].height=24

def generate_excel(account_name,company,subsidiary,as_of,
                   bank_bal,rec_bal,gl_bal,currency='',
                   bank_data=None,rec_rows=None,gl_rows=None):
    findings=investigate(bank_bal,rec_bal,gl_bal,currency,rec_rows)
    wb=openpyxl.Workbook()
    ws1=wb.active; ws1.title='REC Summary'
    _summary_sheet(ws1,account_name,company,subsidiary,as_of,
                   bank_bal,rec_bal,gl_bal,currency or 'N/A',findings)
    ws2=wb.create_sheet('Bank Statement')
    if bank_data: _bank_sheet(ws2,bank_data,as_of)
    ws3=wb.create_sheet('Rec Detail')
    if rec_rows: _rec_detail_sheet(ws3,rec_rows,account_name)
    ws4=wb.create_sheet('General Ledger')
    if gl_rows: _gl_sheet(ws4,gl_rows,account_name)
    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf.getvalue(),findings

# ─── STREAMLIT UI ─────────────────────────────────────────────────────────────
st.set_page_config(page_title='Bank Reconciliation Suite',layout='wide',page_icon='🏦')

st.markdown("""
<style>
  [data-testid="stAppViewContainer"]{background:#EEF2F7;}
  [data-testid="stHeader"]{background:transparent;}
  .block-container{padding-top:1.5rem;padding-bottom:2rem;}
  div[data-testid="metric-container"]{
    background:white;border-radius:12px;padding:1.2rem;
    box-shadow:0 2px 12px rgba(31,56,100,0.10);
    border-left:5px solid #2E75B6;}
  .stExpander{background:white!important;border-radius:12px!important;
    box-shadow:0 1px 6px rgba(0,0,0,0.07)!important;
    border:1px solid #DDE3EE!important;}
  .stExpander summary{font-weight:600;font-size:1.02rem;}
  div[data-testid="stFileUploader"]{
    background:#F8FAFD;border:2px dashed #B0C4DE;
    border-radius:10px;padding:0.5rem;}
  .stButton>button[kind="primary"]{
    background:linear-gradient(135deg,#1F3864,#2E75B6)!important;
    color:white!important;border:none!important;border-radius:10px!important;
    padding:0.65rem 2.5rem!important;font-size:1.05rem!important;
    font-weight:700!important;letter-spacing:.5px!important;
    box-shadow:0 5px 15px rgba(31,56,100,0.35)!important;}
  .stButton>button[kind="secondary"]{border-radius:10px!important;}
  .stDownloadButton>button{
    background:linear-gradient(135deg,#1F7860,#2ECC71)!important;
    color:white!important;border:none!important;border-radius:10px!important;
    font-weight:600!important;box-shadow:0 3px 10px rgba(31,120,96,0.3)!important;}
  hr{border:none!important;border-top:2px solid #2E75B6!important;}
  .stDataFrame{border-radius:10px;overflow:hidden;}
</style>
""",unsafe_allow_html=True)

# ── NetSuite sidebar ──────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### 🔗 NetSuite")
    ns_on = st.toggle("Fetch from NetSuite", value=False, key='ns_on')
    ns_client = None
    if ns_on:
        try:    _ns_cfg = dict(st.secrets.get("netsuite", {}))
        except: _ns_cfg = {}
        ns_acct = st.text_input("Account ID",      value=_ns_cfg.get("account_id",""),      key='ns_acct_id')
        ns_ck   = st.text_input("Consumer Key",    value=_ns_cfg.get("consumer_key",""),    type="password", key='ns_ck')
        ns_cs   = st.text_input("Consumer Secret", value=_ns_cfg.get("consumer_secret",""), type="password", key='ns_cs')
        ns_ti   = st.text_input("Token ID",        value=_ns_cfg.get("token_id",""),        type="password", key='ns_ti')
        ns_ts   = st.text_input("Token Secret",    value=_ns_cfg.get("token_secret",""),    type="password", key='ns_ts')
        if all([ns_acct, ns_ck, ns_cs, ns_ti, ns_ts]):
            ns_client = NetSuiteClient(ns_acct, ns_ck, ns_cs, ns_ti, ns_ts)
            if 'ns_bank_accts' not in st.session_state:
                with st.spinner("Connecting to NetSuite..."):
                    try:
                        st.session_state.ns_bank_accts = ns_client.get_bank_accounts()
                        st.success(f"Connected — {len(st.session_state.ns_bank_accts)} bank accounts found")
                    except Exception as e:
                        st.error(f"Connection failed: {e}")
                        st.session_state.ns_bank_accts = []
            if st.button("🔄 Refresh accounts"):
                del st.session_state['ns_bank_accts']
                st.rerun()
        else:
            st.info("Enter all 5 credentials to connect.")

# ── App Header ────────────────────────────────────────────────────────────────
st.markdown("""
<div style="background:linear-gradient(135deg,#1F3864 0%,#2E75B6 60%,#1F7860 100%);
     padding:2.2rem 2.5rem;border-radius:16px;margin-bottom:1.5rem;
     box-shadow:0 6px 24px rgba(31,56,100,0.35)">
  <div style="display:flex;align-items:center;gap:1rem">
    <span style="font-size:2.5rem">🏦</span>
    <div>
      <h1 style="color:white;margin:0;font-size:2rem;letter-spacing:.5px;font-weight:800">
        Bank Reconciliation Suite</h1>
      <p style="color:#D9E1F2;margin:0.2rem 0 0;font-size:1rem">
        Valsoft Corporation  —  Automated Multi-Bank Reconciliation Platform</p>
    </div>
  </div>
</div>
""",unsafe_allow_html=True)

col_info,col_btn=st.columns([5,1])
with col_info:
    st.caption(f"💡  Materiality threshold: **${MATERIALITY:,}**  |  Differences below this are flagged as Not Material (NM)  |  Supported banks: {', '.join(BANKS)}")
with col_btn:
    if 'n_accounts' not in st.session_state: st.session_state.n_accounts=1
    if st.button('➕  Add Account',use_container_width=True): st.session_state.n_accounts+=1

st.markdown("")

accounts=[]
for i in range(st.session_state.n_accounts):
    with st.expander(f'📂  Account {i+1}',expanded=(i==0)):
        f1,f2,f3=st.columns(3)
        pdf_file=f1.file_uploader('🏦  Bank Statement PDF',type=['pdf'],key=f'pdf_{i}',
                                   help='Download from your bank portal')

        use_ns_i = ns_on and ns_client is not None
        ns_acct_id_i = None
        if use_ns_i:
            ns_accts = st.session_state.get('ns_bank_accts', [])
            if ns_accts:
                opts = [name for _, name in ns_accts]
                sel  = f2.selectbox('📋  NetSuite Bank Account', opts, key=f'ns_sel_{i}')
                ns_acct_id_i = ns_accts[opts.index(sel)][0]
                f3.info("Rec Detail & GL will be fetched live from NetSuite.")
            else:
                f2.warning("No NetSuite accounts loaded — check sidebar connection.")
            rec_file = None; gl_file = None
        else:
            rec_file=f2.file_uploader('📋  Rec Detail  (NetSuite XLS)',type=['xls','xlsx'],key=f'rec_{i}',
                                       help='Export from NetSuite Reconciliation Detail report')
            gl_file =f3.file_uploader('📒  GL Individual  (NetSuite XLS)',type=['xls','xlsx'],key=f'gl_{i}',
                                       help='Export from NetSuite Individual GL report')

        # Auto-populate account name from PDF filename
        name_key=f'name_{i}'; prev_key=f'_prev_pdf_{i}'
        if pdf_file:
            if st.session_state.get(prev_key)!=pdf_file.name:
                st.session_state[name_key]=name_from_filename(pdf_file.name)
                st.session_state[prev_key]=pdf_file.name

        c1,c2,c3=st.columns([3,1,2])
        name=c1.text_input('Account Name',key=name_key,placeholder='Auto-filled from PDF filename — edit if needed')
        bank=c2.selectbox('Bank',['Auto-detect']+BANKS,key=f'bank_{i}')
        sub =c3.text_input('Subsidiary',key=f'sub_{i}',placeholder='e.g.  Valsoft France SARL')

        with st.expander('✏️  Manual balance override  (rarely needed)',expanded=False):
            use_override=st.checkbox('Override auto-detected balance',key=f'use_override_{i}',
                                     help='Check this to manually specify the closing balance from the bank statement.')
            manual_bal=None
            if use_override:
                manual_bal=st.number_input('Bank statement closing balance',value=0.0,
                                           step=0.01,format='%.2f',key=f'manual_bal_{i}',
                                           help='Enter the closing balance exactly as shown on the bank statement.')
            else:
                st.caption('Leave blank to use the auto-detected balance from the PDF.')
        accounts.append({'name':name,'bank':bank,'sub':sub,'pdf':pdf_file,'rec':rec_file,'gl':gl_file,
                         'use_ns':use_ns_i,'ns_account_id':ns_acct_id_i,'manual_bal':manual_bal if use_override else None})

st.markdown("---")

if st.button('⚙️  Generate Reconciliations',type='primary'):
    results,errors=[],[]
    bar=st.progress(0,text='Initialising...')

    for i,acct in enumerate(accounts):
        label=acct['name'] or f'Account {i+1}'
        use_ns = acct.get('use_ns') and ns_client

        if use_ns:
            if not acct['pdf']: errors.append(f'**{label}**: Missing bank PDF.'); continue
            if not acct.get('ns_account_id'): errors.append(f'**{label}**: No NetSuite account selected.'); continue
        else:
            if not all([acct['pdf'],acct['rec'],acct['gl']]):
                errors.append(f'**{label}**: Missing files — upload all 3.'); continue

        acct['pdf'].seek(0)
        bank_data,err=extract_bank_data(acct['pdf'].read(),acct['bank'])
        if err and acct.get('manual_bal') is None: errors.append(f'**{label}** (PDF): {err}'); continue
        if bank_data is None: bank_data={}
        if acct.get('manual_bal') is not None: bank_data['balance']=acct['manual_bal']

        if use_ns:
            period_end=_period_end(bank_data)
            try:
                rec_bal,as_of,acc_name,rec_rows=ns_client.fetch_rec_detail(acct['ns_account_id'],period_end)
                if rec_bal is None: errors.append(f'**{label}** (NetSuite Rec): No reconciliation found for {period_end}.'); continue
                gl_bal,err,gl_rows=ns_client.fetch_gl(acct['ns_account_id'],as_of or period_end)
                if gl_bal is None: errors.append(f'**{label}** (NetSuite GL): {err}'); continue
            except Exception as e:
                errors.append(f'**{label}** (NetSuite): {e}'); continue
        else:
            rec_bal,as_of,acc_name,rec_rows=parse_rec_detail(acct['rec'].read())
            if rec_bal is None: errors.append(f'**{label}** (Rec Detail): Could not extract balance.'); continue

            gl_bal,err,gl_rows=parse_gl(acct['gl'].read(),as_of)
            if gl_bal is None: errors.append(f'**{label}** (GL): {err}'); continue

        currency=''
        for row in (gl_rows or []):
            if len(row)>18 and row[18] and str(row[18]).strip() not in ('','Currency'):
                currency=str(row[18]).strip(); break
        currency=currency or bank_data.get('currency','')

        excel,findings=generate_excel(
            account_name=acc_name or label,company='Valsoft Corporation Inc.',
            subsidiary=acct['sub'],as_of=as_of,
            bank_bal=bank_data['balance'],rec_bal=rec_bal,gl_bal=gl_bal,
            currency=currency,bank_data=bank_data,rec_rows=rec_rows,gl_rows=gl_rows)

        results.append({'name':label,'excel':excel,'bank':bank_data['balance'],
                        'rec':rec_bal,'gl':gl_bal,'findings':findings,'currency':currency})
        bar.progress((i+1)/len(accounts),text=f'✓  {label}')

    bar.empty()
    for err in errors: st.error(err)

    if results:
        import pandas as pd
        st.success(f"✅  Generated **{len(results)}** reconciliation report(s) — ready for download")
        st.markdown("")

        # KPI cards
        cols=st.columns(min(len(results),4))
        for idx,r in enumerate(results):
            all_ok=all(f['status'] in ('MATCH','NM') for f in r['findings'])
            icon='✅' if all_ok else '⚠️'
            cols[idx%4].metric(f"{icon}  {r['name']}",
                               f"{r['bank']:,.2f} {r['currency']}",
                               f"GL diff: {r['bank']-r['gl']:+,.2f}")

        st.markdown("#### 📊  Summary")
        rows_df=[]
        for r in results:
            ok=all(f['status'] in ('MATCH','NM') for f in r['findings'])
            rows_df.append({'Account':r['name'],'Bank Balance':r['bank'],'Rec Balance':r['rec'],
                            'GL Balance':r['gl'],'Var Bank/GL':round(r['bank']-r['gl'],2),
                            'Var Bank/Rec':round(r['bank']-r['rec'],2),
                            'Status':'✅ Reconciled' if ok else '⚠️ Variance'})
        st.dataframe(pd.DataFrame(rows_df),hide_index=True,use_container_width=True)

        flagged=[(r,f) for r in results for f in r['findings'] if f['status']=='VARIANCE']
        if flagged:
            st.markdown("#### 🔍  Investigation Required")
            for r,f in flagged:
                with st.expander(f"⚠️  {r['name']}  —  {f['label']}  |  Variance: {f['var']:+,.2f} {r['currency']}",expanded=True):
                    c1,c2=st.columns(2)
                    with c1:
                        st.markdown("**🔎  Possible Causes:**")
                        for cause in f['causes']: st.markdown(f"- {cause}")
                    with c2:
                        st.markdown("**✅  Suggested Actions:**")
                        for sug in f['suggestions']: st.markdown(f"→ {sug}")

        st.markdown("---")
        if len(results)==1:
            r=results[0]; fname=f"Rec_{r['name']}.xlsx".replace(' ','_')
            st.download_button(f'📥  Download  {fname}',data=r['excel'],file_name=fname,
                mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        else:
            zip_buf=io.BytesIO()
            with zipfile.ZipFile(zip_buf,'w') as zf:
                for r in results:
                    zf.writestr(f"Rec_{r['name']}.xlsx".replace(' ','_'),r['excel'])
            zip_buf.seek(0)
            st.download_button('📥  Download All Reconciliations (ZIP)',data=zip_buf.getvalue(),
                file_name='Bank_Reconciliations.zip',mime='application/zip')
