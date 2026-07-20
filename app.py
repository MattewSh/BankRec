import streamlit as st
import pdfplumber
import xml.etree.ElementTree as ET
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re, zipfile, io, json
from pathlib import Path
from datetime import datetime

TRACKER_FILE = Path(__file__).parent / 'rec_tracker.json'
REPORTS_DIR  = Path(__file__).parent / 'reports'
REPORTS_DIR.mkdir(exist_ok=True)

# ── Password gate ──────────────────────────────────────────────────────────────
if not st.session_state.get('authenticated'):
    st.markdown("""
<div style="max-width:400px;margin:6rem auto 0;padding:2.5rem;background:white;
  border-radius:20px;box-shadow:0 8px 40px rgba(20,41,90,0.14);
  border-top:4px solid #C9A84C;text-align:center;">
  <div style="font-size:2rem;margin-bottom:0.5rem;">🔒</div>
  <div style="color:#14294A;font-weight:800;font-size:1.2rem;margin-bottom:0.3rem;">VBS Reconciliation Suite</div>
  <div style="color:#6A82A8;font-size:0.8rem;margin-bottom:1.5rem;">Valsoft Corporation · Authorized Access Only</div>
</div>
""", unsafe_allow_html=True)
    _pwd = st.text_input('Password', type='password', placeholder='Enter access password…', label_visibility='collapsed')
    if _pwd:
        try:
            _correct = st.secrets['APP_PASSWORD']
        except Exception:
            _correct = ''
        if _pwd == _correct:
            st.session_state['authenticated'] = True
            st.rerun()
        else:
            st.error('Incorrect password. Please try again.')
    st.stop()

def _load_tracker():
    try:
        if TRACKER_FILE.exists():
            return json.loads(TRACKER_FILE.read_text(encoding='utf-8'))
    except: pass
    return []

def _save_tracker(new_entries):
    data = _load_tracker()
    data.extend(new_entries)
    try: TRACKER_FILE.write_text(json.dumps(data, indent=2, default=str), encoding='utf-8')
    except: pass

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
BANKS=['BOA','BMO','BNP','VNB','TD',
       'ABN','ANZ','ASLNG','BA','BARC','BBVA','BEVO','BKMA','BKT','BLOM',
       'BNC','BOI','BOP','BPGO','BUS','CA','CAB','CAIX','CB','CBAN','CCD',
       'CCM','CHRD','CIBC','CIC','CM','CMA','CMB','CNB','CNCBI','CSX','CTZB',
       'DCS','DDB','DNB','EB','FCDQ','FDRL','HBAN','HDFC','HSBC','IBER','ING',
       'JPM','JPMCB','LB','LBC','LCL','MPSB','NAT','NWBK','NYK','OPEX','PFP',
       'PNC','PNP','RAB','RABO','RBC','RC','REVO','SB','SBT','SCB','SCKB',
       'SCOT','SEB','SGB','SHB','SSB','SSKM','TB','TKB','UBS','UC','ULS',
       'VB','VGL','WBO','WFB','WISE']
BANK_ACCOUNTS = [
    '110001 : VKMS-JPM-USD-3082',
    '110002 : VKMS-JPM-USD-3090',
    '110003 : VKMS-JPM-USD-3108',
    '110004 : MAC-VNB-USD-6018',
    '110005 : CSAS-HSBC-GBP-0756',
    '110006 : XLD-TD-USD-8471',
    '110007 : XLD-TD-USD-4269',
    '110008 : XLD-VNB-USD-3176',
    '110009 : MAC-VNB-USD-5992',
    '110011 : MPBS-VNB-USD-6018',
    '110012 : VKMS-VNB-USD-8757',
    '110013 : MPBS US VNB-6107',
    '110014 : MAC-TD-USD-8625',
    '110015 : AST-VNB-USD-7812',
    '110016 : AST-VNB-USD-7839',
    '110017 : AST-ANZ-AUD-3501',
    '110018 : MANOS VNB US 1097',
    '110019 : US PAYONEER USD',
    '110020 : Amazon MUO Balance CAD',
    '110021 : Amazon MUO Balance GBP',
    '110022 : VS-TD-CAD-1977',
    '110023 : VS-TD-USD-7861',
    '110024 : CA TD DI VT CAD 42XY98',
    '110025 : CA TD DI VT USD 42XY98',
    '110026 : US Jeffries VT USD 1872',
    '110027 : TD LINE OF CREDIT USD #7918',
    '110028 : TD LINE OF CREDIT CAD #5074',
    '110029 : CSS-TD-USD-8455',
    '110030 : VS-TD-CAD-1926',
    '110031 : ITI-TD-CAD-5058',
    '110033 : VS-TD-USD-8625',
    '110034 : VS-TD-USD-8159',
    '110035 : DMS-TD-USD-1821',
    '110036 : VS-TD-USD-7489',
    '110037 : US TD IQ-IQ USD-2211',
    '110038 : US TD IQ-IQ USD-1119',
    '110039 : IQ-BMO-USD-3979',
    '110040 : IQ-BOA-USD-9901',
    '110041 : IQ-VNB-USD-9877',
    '110042 : DMC-TD-USD-1931',
    '110043 : US TD DM-DM USD-3930',
    '110044 : DMC-BMO-USD-9078',
    '110046 : CIS-CB-USD-2452',
    '110048 : ALD-TD-USD-1222',
    '110055 : PT-TD-USD-0222',
    '110056 : PT-VNB-USD-2505',
    '110057 : PT-TD-USD-1249',
    '110058 : HD-VNB-USD-9367',
    '110059 : HD-TD-USD-3477',
    '110060 : HD-TD-USD-3485',
    '110061 : DMS-VNB-USD-9626',
    '110062 : US TD VS-XL USD 4269',
    '110063 : BARS-VNB-USD-3588',
    '110064 : BARS-TD-USD-2932',
    '110065 : BARS-BMO-USD-9424',
    '110066 : IQEMEA-SB-GBP-5907',
    '110067 : IQEMEA-LB-GBP-3868',
    '110068 : IQEMEA-SB-GBP-5923',
    '110069 : BB US VNB BB BB USD 3561',
    '110070 : VS-VNB-USD-3588',
    '110071 : VS-VNB-USD-3628',
    '110072 : CSS-USD-USD-1830',
    '110073 : PT-VNB-USD-1822',
    '110074 : SARS-VNB-USD-1814',
    '110075 : US VNB CD-CD USD 2978',
    '110076 : SARS-VNB-USD-3435',
    '110077 : SARS-TD-USD-8617',
    '110078 : XLD-USD-USD-3184',
    '110079 : CRX-VNB-USD-9249',
    '110080 : CRX-VNB-USD-8145',
    '110081 : GGG-TD-USD-8633',
    '110082 : GGG-TD-CAD-2906',
    '110083 : DMS-TD-USD-1230',
    '110084 : CIS-TD-USD-2038',
    '110085 : CIS-VNB-USD-8846',
    '110086 : GGG-LBC-CAD-5801',
    '110087 : IBS-NYK-DKK-9430',
    '110088 : IBS-NYK-DKK-9791Inactive',
    '110089 : IBS-NYK-DKK-9783Inactive',
    '110090 : IBS-NYK-DKK-9775',
    '110092 : ATN-VNB-USD-6166',
    '110095 : SWT-HD-USD-7863',
    '110096 : ATN-VNB-USD-6158',
    '110098 : SWT-VS-USD-7804',
    '110099 : ITI-RBC-CAD-0561',
    '110100 : DSL-NAT-GBP-2263',
    '110101 : DSL-RBC-CAD-XXXX',
    '110102 : DSL-NAT-GBP-5879',
    '110103 : DSL-NAT-EUR-8848',
    '110104 : DSL-NAT-CAD-2020',
    '110105 : DSL-NAT-GBP-4173',
    '110106 : DSL-NAT-USD-2133',
    '110107 : ITI-TD-CAD-1116',
    '110108 : ITI-TD-CAD-0903',
    '110109 : WYS-USD-USD-1062',
    '110110 : WYS-USD-USD-0937',
    '110111 : CA RBC - ITI CAD 0561',
    '110112 : VSF-BUS-USD-9712',
    '110113 : CMS-USD-USD-7820',
    '110114 : CMS-ANZ-AUD-3477',
    '110115 : CMS-SB-GBP-7651',
    '110116 : CMS-SB-EUR-9744',
    '110117 : CMS-TD-AUD-7952',
    '110118 : CMS-TD-GBP-7963',
    '110119 : CMS-TD-NZD-7974',
    '110120 : CMS-TD-EUR-8106',
    '110121 : CMS-ANZ-AUD-9848',
    '110122 : CMS-ANZ-NZD-3300',
    '110123 : VS-ANZ-NZD-9300',
    '110124 : IQEMEA-HSBC-GBP-8970',
    '110125 : IQEMEA-HSBC-EUR-8372',
    '110126 : IQEMEA-HSBC-USD-8372',
    '110127 : UK PAYPAL THM LTD USD',
    '110128 : UK PAYPAL THM LTD GBP',
    '110129 : UK PAYPAL THM LTD EUR',
    '110130 : UK PAYPAL THM LTD AUD',
    '110131 : THM-BARC-GBP-4973',
    '110132 : THM-BARC-USD-6011',
    '110133 : THM-BARC-EUR-8788',
    '110134 : THM-BARC-AUD-3299',
    '110135 : THM-SB-GBP-4211',
    '110136 : THM-SB-USD-7144',
    '110137 : THM-SB-EUR-7131',
    '110138 : THM-SB-AUD-7364',
    '110139 : THM-SB-NZD-7157',
    '110140 : THM-TD-GBP-8491',
    '110141 : THM-TD-USD-8498',
    '110142 : THM-TD-EUR-8469',
    '110143 : THM-TD-AUD-8535',
    '110145 : THM-ANZ-AUD-9284',
    '110146 : THM-USD-USD-3443',
    '110147 : SBK-ABN-EUR-305',
    '110148 : SBK-ABN-EUR-500',
    '110149 : EU ABN AMRO-SBK EUR 36.305',
    '110150 : ITI-TD-CAD-1827',
    '110151 : VS ITI-TD CAD 5058',
    '110152 : NVT-RBC-USD-1475-INACTIVE',
    '110153 : ITI-TD-CAD-5689',
    '110154 : NVT-RBC-CAD-1023-INACTIVE',
    '110155 : NVT-PayPal CAD',
    '110156 : NVT-PayPal USD',
    '110157 : NVT-PayPal AUD',
    '110158 : NVT-PayPal GBP',
    '110159 : VSF-VNB-USD-1704',
    '110160 : NVT-VNB-USD-2026',
    '110161 : DTS-BARC-GBP-4636',
    '110162 : DTS-BARC-GBP-0215',
    '110163 : DTS-BARC-USD-6466',
    '110164 : SCC-VNB-USD-2123',
    '110165 : SCC-VNB-USD-2018',
    '110166 : IBS-DNB-SEK-3005',
    '110167 : IBS-DNB-NOK-0652',
    '110169 : IBS-NYK-EUR-0054Inactive',
    '110170 : ALD-TD-CAD-1086',
    '110171 : FGR-CSX-CHF-1508',
    '110172 : FGR-CSX-CHF-1510',
    '110173 : FGR-CSX-CHF-1517',
    '110174 : FGR-CSX-EUR-1520',
    '110175 : FGR-CSX-USD-1521',
    '110176 : BDO-PHP-FPH-7493',
    '110177 : BDO-PHP-FPH-0781',
    '110178 : BPI-PHP-FPH-0154',
    '110179 : BPI-PHP-FPH-1646',
    '110180 : FSA-CSX-CHF-5801',
    '110181 : FSA-CSX-CHF-8011',
    '110182 : FSA-CSX-USD-5802',
    '110183 : FSI-CSX-CHF-8871',
    '110184 : FSI-CSX-SGD-8872',
    '110185 : FDU-CSX-CHF-3331',
    '110186 : FDU-CSX-EUR-3321',
    '110187 : FDU-CSX-USD-3322',
    '110188 : VSUK-BNP-GBP-0017',
    '110189 : IBS-DNB-NOK-0793',
    '110191 : ASEGER-VB-EUR-0051',
    '110192 : FSA-PFP-CHF-7333',
    '110193 : ASENL-RAB-EUR-6161',
    '110194 : WS-BNP-GBP-0261',
    '110195 : WS-BNP-EUR-0012',
    '110196 : ASEAU-SGB-AUD-7011',
    '110197 : ASEUS-SBT-USD-8429',
    '110198 : ASEUS-TD-USD-8064',
    '110199 : MSE-ABN-EUR-4639',
    '110200 : MSH-ABN-EUR-9480',
    '110201 : VCTS-TD-CAD-4298',
    '110202 : VCTS-TD-CAD-4271',
    '110203 : ASP-VNB-USD-3294',
    '110204 : VCTS-VNB-USD-3545',
    '110205 : VCTS-TD-USD-3683',
    '110206 : FLT-DDB-GBP-8102',
    '110207 : FLT-DDB-GBP-8129',
    '110208 : IQA-ANZ-AUD-9671',
    '110209 : IQA-ANZ-AUD-7252',
    '110210 : IQA-PayPal AUD',
    '110211 : ATR-VNB-USD-3407',
    '110212 : ATR-VNB-USD-3466',
    '110213 : AWS-VNB-USD-3393',
    '110214 : AWS-VNB-USD-3458',
    '110215 : ITI-TD-CAD-8689',
    '110216 : IBSF-BNP-EUR-4221',
    '110217 : BOLD-BARC-GBP-2323',
    '110218 : CSX-USD-FGR-1523',
    '110219 : DMC-TD-USD-3930',
    '110220 : IQ-TD-USD-1119',
    '110221 : IQ-TD-USD-2211',
    '110222 : THM-VNB-USD-3443',
    '110223 : MPBS-VNB-USD-6107',
    '110224 : CSS-VNB-USD-2978',
    '110225 : BARS-VNB-USD-3561',
    '110226 : VSUK-BNP-EUR-0025 - Inactive',
    '110227 : BOLDC-BARC-GBP-8483',
    '110228 : BOLDC-BARC-GBP-5628',
    '110229 : BOLDC-BARC-EUR-8444',
    '110232 : AIM-HBAN-USD-5747',
    '110233 : AIM-HBAN-USD-5623',
    '110234 : AIM-HBAN-USD-5343',
    '110235 : VS-VNB-USD-3385',
    '110236 : AIM-VNB-USD-4012',
    '110237 : ESO-TD-CAD-5058',
    '110238 : BOLD-BNP-GBP-2010',
    '110239 : ESO-RBC-CAD-0561',
    '110241 : VS-VNB-USD-3997',
    '110242 : CADI-BNP-EUR-1018',
    '110243 : VS-VNB-USD-3326',
    '110244 : VS-VNB-USD-3334',
    '110245 : ASEPLC-BNP-GBP-3016',
    '110246 : ASEPLC-BNP-EUR-3024',
    '110247 : ASEPLC-BNP-USD-3032',
    '110248 : ASEPLC-HSBC-GBP-6523',
    '110249 : ASEPLC-HSBC-GBP-6515',
    '110250 : ASEPLC-HSBC-EUR-5679',
    '110251 : ASEPLC-HSBC-USD-4817',
    '110252 : AFI-HSBC-GBP-6795',
    '110253 : IDHM-NWBK-GBP-4725',
    '110254 : IDHM-NWBK-SEK-2314',
    '110255 : IDHM-NWBK-EUR-6536',
    '110256 : IDHM-NWBK-GBP-2096',
    '110257 : MIBS-ABN-EUR-2014',
    '110258 : MIBS-ING-EUR-1890',
    '110259 : MIBS-ING-EUR-4247',
    '110260 : MIBS-ING-USD-1417',
    '110261 : CMS-USD-USD-5010',
    '110262 : VS-BMO-CAD-9369',
    '110263 : TD GIC USD',
    '110264 : ANZ Term Deposit 4534',
    '110265 : ANZ Term Deposit 2841',
    '110266 : **DNU VS - PayPal',
    '110267 : VS - PayPal CAD',
    '110268 : VS - PayPal AUD',
    '110269 : VS - PayPal NZD',
    '110270 : VS - PayPal EUR',
    '110271 : VS - PayPal GBP',
    '110274 : IBS-NYK-DKK-2334',
    '110275 : IBS-DNB-NOK-3005',
    '110276 : NOR DNB IBSDK-IBSDK NOK 0652',
    '110277 : NOR DNB IBSDK-IBSDK NOK 0793',
    '110278 : ITI-RBC-CAD-8889',
    '110279 : VS-ANZ-AUD-3501',
    '110280 : ASENL-RAB-EUR-0239',
    '110281 : BOLD-BARC-GBP-8483-DONOT-USE',
    '110282 : BOLD-BARC-GBP-5628-DONOT-USE',
    '110283 : BOLD-BARC-EUR-8444-DONOT-USE',
    '110284 : VCTS-VNB-USD-8420',
    '110285 : BOLDC-BARC-GBP-2323-DONOT USE',
    '110286 : VS-VNB-USD-3377',
    '110287 : MSE-BNP-EUR-3644',
    '110288 : DSL-BNP-GBP-0018',
    '110289 : DTS-BNP-GBP-1014',
    '110290 : ASEGER-BNP-EUR-8014',
    '110291 : ASENL-BNP-EUR-3059',
    '110292 : ASEGRP-BNP-GBP-1012',
    '110293 : VSUK-BNP-EUR-0033',
    '110294 : IROS-TD-CAD-6002',
    '110295 : DPSI-TD-CAD-7815',
    '110296 : DPSI-TD-CAD-7831',
    '110297 : DPSI-TD-USD-4612',
    '110298 : NRCH-TD-CAD-7920',
    '110299 : NRCH-TD-CAD-7939',
    '110300 : DPSI-VNB-USD-3636',
    '110301 : DPSI-VNB-USD-3407',
    '110302 : NRCH-VNB-USD-3466',
    '110303 : NRCH-VNB-USD-2072',
    '110304 : VPAY-VNB-USD-2258',
    '110305 : WORKCA-RBC-CAD-8125',
    '110306 : WORKCA-RBC-USD-5831',
    '110307 : WORKCA-RBC-CAD-5558',
    '110308 : WORKUS-RBC-CAD-9308',
    '110309 : WORKUS-RBC-USD-2753',
    '110310 : MIBS-ING-EUR-6297',
    '110311 : ASEGRP-HSBC-GBP-6531',
    '110312 : INATU-JPM-USD-1813',
    '110313 : INATS-JPM-USD-0543',
    '110314 : INATI-HDFC-INR-2070',
    '110315 : INATI-JPM-INR-8339',
    '110316 : INATI-JPM-USD-2270',
    '110317 : INATM-JPM-AED-5893',
    '110318 : INAT-JPM-USD-1212',
    '110319 : INAT-JPM-EUR-1211',
    '110320 : INAT-JPM-GBP-1210',
    '110321 : WOOD-BOA-USD-6627',
    '110324 : EUFM-SHB-USD-2049',
    '110325 : EUFM-WISE-GBP-2478',
    '110326 : EUFM-SHB-EUR-2030',
    '110327 : EUFM-SHB-DKK-8142',
    '110328 : WORKUS-BMO-USD-8775',
    '110329 : WORKHG-SCOT-CAD-1916',
    '110330 : CSL-BARC-GBP-4903',
    '110331 : GSDC-BLOM-USD-9911',
    '110332 : WORKUS-RBC-CAD-6824',
    '110333 : ASEED-BA-EUR-2207',
    '110334 : IBS-BNP-DKK-1016',
    '110335 : IBS-BNP-EUR-1024',
    '110336 : AASI-TD-CAD-7858',
    '110337 : AASI-TD-CAD-7823',
    '110338 : AASI-TD-USD-4728',
    '110339 : WOOD-VNB-USD-2137',
    '110400 : GSDC-BLOM-LBP-9912',
    '110401 : SCTEI-VNB-USD-2110',
    '110402 : US VNB VS-BB USD 2145',
    '110403 : WORKUS-VNB-USD-2145',
    '110404 : EUFM-BNP-DKK-0018',
    '110405 : EUFM-BNP-EUR-0026',
    '110406 : EUFM-BNP-USD-0034',
    '110407 : HD-VNB-USD-3628',
    '110408 : FQA-CHF-CLEARING',
    '110409 : FDU-AED-CLEARING',
    '110410 : MHR-EUR-CLEARING',
    '110411 : RMA-ULS-GBP-2034',
    '110412 : RMA-ULS-GBP-2117',
    '110413 : WOOD IBANFIRST-USD',
    '110414 : WOOD IBANFIRST-EUR',
    '110415 : SBK-BNP-EUR-9138',
    '110416 : MIBS-BNP-EUR-9111',
    '110417 : MIBS-BNP-USD-9685',
    '110418 : THM-BNP-GBP-4017',
    '110419 : IDHM-BNP-GBP-5013',
    '110420 : CSAS-BNP-GBP-6019',
    '110421 : VSUK-BNP-EUR-0025',
    '110422 : FGR-CSX-PHP-1523',
    '110423 : CADI-EUR-CLEARING',
    '110424 : FLT-BNP-GBP-7015',
    '110425 : MGS-EUR-CLEARING',
    '110426 : MSH-EUR-CLEARING',
    '110427 : IROS-USD-CLEARING',
    '110428 : THM-BNP-AUD-4033',
    '110429 : THM-BNP-USD-4041',
    '110430 : THM-BNP-EUR-4025',
    '110431 : OCTV-CM-EUR-0128',
    '110432 : OCTV-LCL-EUR-6B50',
    '110433 : OCTV-CIC-EUR-0150',
    '110434 : OCTV-BPGO-EUR-0401',
    '110435 : ASEUS-VNB-USD-1097',
    '110436 : NEXE-VNB-USD-2765',
    '110437 : NEXE-VNB-USD-3532',
    '110438 : ITI-TD-CAD-8792',
    '110439 : AASI-USD-Clearing',
    '110440 : DTRC-VNB-USD-2714',
    '110441 : DTRC-VNB-USD-2692',
    '110442 : AASI-CAD-Clearing',
    '110443 : PCR-VNB-USD-2706',
    '110444 : KIVU-VNB-USD-2161',
    '110445 : FREI-BNP-EUR-7012',
    '110446 : ASP-VNB-USD-2757',
    '110447 : VSUK-BNP-GBP-0059',
    '110448 : BDK-TKB-CHF-9602',
    '110449 : FREI-BKMA-EUR-3666',
    '110450 : TTG-VNB-USD-3559',
    '110451 : TTG-VNB-USD-3583',
    '110452 : FREI-BNP-EUR-0041',
    '110453 : BDK-CHF-CLEARING',
    '110454 : IQEMEA-BNP-GBP-0038',
    '110455 : VSUK-BNP-CHF-0075',
    '110456 : WOODFR-BNP-EUR-9077',
    '110457 : MONA-ING-EUR-9583',
    '110458 : INATI-HDFC Gratuity-INR-3579',
    '110459 : MONA-ING-EUR-1602',
    '110460 : ASEFR-BNP-EUR-3201',
    '110463 : IQ-VNB-USD-2817',
    '110464 : GBBIS-VNB-USD-3567',
    '110465 : ICD-ING-EUR-1011',
    '110466 : MONANL-ING-EUR-7789',
    '110467 : P2C-ING-EUR-3513',
    '110468 : ASEFR-HSBSC-EUR-4446',
    '110469 : GBBIS-VNB-USD-3591',
    '110470 : KIVU-TD-CAD-8307',
    '110471 : DMB-VNB-USD-3664',
    '110472 : KIVU-TD-CAD-8293',
    '110473 : DMB-VNB-USD-3613',
    '110474 : IBS-BNP-NOK-1032',
    '110475 : IBS-BNP-SEK-1040',
    '110476 : VS-BNP-EUR-7722',
    '110477 : OPTM-BNP-GBP-2028',
    '110478 : FUSN-TD-CAD-1030_',
    '110479 : FUSN-VNB-USD-3702',
    '110480 : FUSN-VNB-USD-3699',
    '110481 : KIVU-USD-Clearing',
    '110482 : KIVU-CAD-Clearing',
    '110483 : VPAY-VNB-USD-3184',
    '110484 : JBL-VNB-USD-3710',
    '110485 : JBL-VNB-USD-3729',
    '110486 : VSUK-BNP-USD-0091',
    '110487 : BDK-CSX-CHF-1000',
    '110488 : KLPTKPR-SCKB-CHF-1313',
    '110489 : KLPTKPR-SCKB-CHF-2112',
    '110490 : KLPTKPR-SCKB-CHF-1411',
    '110491 : KLPTKBV-ING-EUR-1396',
    '110492 : KLPTKBV-ABN-EUR-1926',
    '110493 : KLPTKBV-ABN-EUR-5609',
    '110494 : KLPTKI-BEVO-EUR-2006',
    '110495 : KLPTKTP-BEVO-EUR-6900',
    '110496 : KLPTKST-BEVO-EUR-4000',
    '110497 : KLPTKP-CMB-EUR-8200',
    '110498 : KLPTKP-BEVO-EUR-1000',
    '110499 : KLPTKAG-BEVO-EUR-3002',
    '110500 : KLPTKNA-JPM-USD-1086',
    '110501 : KLPTKNA-JPM-USD-7765',
    '110502 : KLPTKUK-LB-GBP-0995',
    '110503 : KLPTKIT-UC-EUR-5417',
    '110505 : KLPTKSAS-CA-EUR-2453',
    '110506 : MDE-BNP-EUR-6016',
    '110507 : MONA-BNP-EUR-2996',
    '110508 : PCR-VNB-USD-3334',
    '110509 : FSA-CSX-GBP-8021',
    '110510 : FUSN-TD-CAD-1030',
    '110511 : MWMG-BNP-SEK-7131',
    '110512 : MWMG-BNP-SEK-7115',
    '110513 : VSUK-BNP-SEK-0083',
    '110514 : ASEED-BNP-EUR-0100',
    '110515 : KLPTKPR-SCKB-EUR-2112',
    '110516 : KLPTKPR-SCKB-EUR-1313',
    '110517 : KLPTKPR-SCKB-USD-1313',
    '110518 : KMXO-RABO-EUR-8386',
    '110519 : KMXO-BNP-EUR-3003',
    '110520 : MPS-EUR-8364',
    '110521 : ASEIT-MPSB-EUR-8364',
    '110522 : ICL-BOA-USD-4813',
    '110523 : ICL-BOA-USD-3674',
    '110524 : ICL-BOA-USD-4826',
    '110526 : ICLGS-BOI-EUR-6375',
    '110527 : ASEES-BNP-EUR-4001',
    '110528 : ALNC-BOP-USD-3879',
    '110529 : ALNC-BOA-USD-0118-INACTIVE',
    '110530 : ALNC-BOP-USD-0974',
    '110531 : ICLVLS-RBC-CAD-3259',
    '110532 : ICL-VNB-USD-9800',
    '110533 : NPLN-BNP-EUR-7014',
    '110534 : NPLN-BNP-USD-7311',
    '110535 : ASP-TD-CAD-2193-INACTIVE',
    '110536 : ASP-TD-USD-5120',
    '110537 : DMC-VNB-USD-0901',
    '110538 : MGS-ABN-EUR-5608',
    '110539 : MHR-ABN-EUR-1206',
    '110540 : LSBC-WBO-AUD-0014',
    '110541 : WAGE-WBO-AUD-0022',
    '110542 : KEYB-ING-EUR-0060',
    '110543 : EFIN-BPGO-EUR-8645',
    '110544 : EFIN-CCM-EUR-4801',
    '110545 : EFIN-CIC-EUR-0401',
    '110547 : SKDA-BNP-EUR-0100',
    '110548 : SDS-NAT-GBP-9203',
    '110549 : SDS-NAT-GBP-9181',
    '110550 : EASY-WBO-AUD-2546',
    '110551 : COTT-VNB-USD-4901',
    '110552 : COTT-VNB-USD-1401',
    '110553 : VTRA-CAB-USD-1790',
    '110554 : VTRA-CAB-GBP-5908',
    '110555 : VTRAINC-JPMCB-USD-6939',
    '110556 : VTRAGL-CAB-USD-0243',
    '110557 : WORKCA-TD-USD-5163',
    '110558 : WORKCA-TD-CAD-2444',
    '110559 : NVT-TD-CAD-2436',
    '110560 : NVT-TD-USD-5155',
    '110561 : FREI-BNP-CHF-7319',
    '110562 : MPSUS-VNB-USD-5801',
    '110563 : NBIUSA-BOA-USD-3953',
    '110564 : AZIL-WBO-AUD-6177',
    '110565 : VPAYCA-TD-CAD-2428',
    '110566 : TDO-VNB-USD-7800',
    '110567 : TDO-VNB-USD-7301',
    '110568 : VPAYAU-WBO-AUD-9682',
    '110569 : TINA-BKT-EUR-2841',
    '110570 : VS-TD-CHF-8390',
    '110571 : VS-TD-SEK-8412',
    '110572 : VS-TD-DKK-8401',
    '110573 : PRTCGER-SSKM-EUR-0341',
    '110574 : PIMSINC-WFB-USD-5751',
    '110575 : PIMSINC-PNC-USD-9652',
    '110576 : PIMSINC-PNC-USD-5056',
    '110577 : PIMSINC-VNB-USD-2417',
    '110578 : ODL-PNC-USD-5053',
    '110579 : WSTE-VNB-USD-2303',
    '110580 : WSTE-VNB-USD-6102',
    '110581 : VPAY-VNB-USD-0810',
    '110582 : KLPTKUK-BNP-GBP-9013',
    '110583 : TINA-CAIX-EUR-9754',
    '110584 : TINA-BBVA-EUR-3383',
    '110585 : TINA-BKT-USD-0597',
    '110586 : TINA-SB-EUR-3487',
    '110587 : PRTCGER-SSKM-EUR-6609',
    '110588 : TRNDX-TD-CAD-2746',
    '110589 : MWM-CTZB-USD-8809',
    '110590 : MWM-CTZB-USD-0785',
    '110591 : MWM-CTZB-USD-8914',
    '110592 : PRTCSAS-SB-EUR-0549',
    '110593 : PRTCSAS-SB-EUR-2004',
    '110594 : TRNDX-VNB-USD-5906',
    '110595 : AZIL-WBO-AUD-6588',
    '110596 : III-BBVA-EUR-2991',
    '110597 : III-SB-EUR-7319',
    '110598 : DRIL-WBO-AUD-7816',
    '110599 : VTRAINC-VNB-USD-1301',
    '110600 : VS-VNB-USD-0038',
    '110601 : VS-VNB-USD-5802',
    '110602 : ZFRASL-BARC-EUR-0930-INACTIVE',
    '110603 : ZFRGL-BARC-EUR-3423-INACTIVE',
    '110604 : ZFRLTD-BARC-EUR-6416-INACTIVE',
    '110605 : ZFRPTY-WBO-AUD-3595 inactive',
    '110606 : ZFRPTY-WBO-AUD-3595',
    '110607 : ZFRPTY-WBO-AUD-3608',
    '110608 : VPAY-USD-Clearing',
    '110609 : PRTCSAS-BN-CAD-1420',
    '110610 : VSN-BBVA-USD-8030',
    '110611 : VSN-SB-USD-5561',
    '110612 : VSN-IBER-EUR-6516',
    '110613 : VSN-BNP-EUR-8001',
    '110614 : VSN-SB-EUR-8227',
    '110615 : VSN-BBVA-EUR-6972',
    '110616 : VSN-SB-EUR-9304',
    '110617 : VSN-SB-EUR-9986',
    '110618 : PRTC-SB-EUR-0216',
    '110619 : PRTC-SB-EUR-0322 INACTIVE',
    '110620 : PRTC-SB-EUR-0056',
    '110621 : PRTC-BBVA-EUR-3390',
    '110622 : PRTC-BBVA-USD-0017',
    '110623 : WAGE-ANZ-AUD-9157',
    '110624 : VPAYEU-BNP-EUR-0149',
    '110625 : ZFRASL-BARC-GBP-0930',
    '110626 : HYPR-VNB-USD-3803',
    '110627 : HYPR-VNB-USD-0901',
    '110628 : ZFRLTD-BARC-GBP-6416',
    '110629 : ZFRGL-BARC-GBP-3423',
    '110630 : ASLNG-VNB-USD-9903',
    '110631 : ASLNG-VNB-USD-4503',
    '110632 : KLPTKP-BNP-EUR-2016',
    '110633 : PRTC-SB-USD-0322',
    '110634 : PRTC-SB-USD-8905',
    '110635 : PRGTK-BNC-CAD-4329',
    '110636 : KLPTKAG-BNP-EUR-3016',
    '110637 : ZFRASL-BARC-GBP-1937',
    '110639 : ZFRGL-BARC-GBP-0941',
    '110640 : ZFRLTD-BARC-GBP-5591',
    '110641 : PRGTK-CCD-CAD-5116-INACTIVE',
    '110642 : PRGTK-CCD-USD-7085-INACTIVE',
    '110643 : TNRM-VNB-USD-7701',
    '110644 : VSN-BNP-USD-8002',
    '110645 : VCORP-BNP-EUR-0158',
    '110646 : GDCLBN-BLOM-USD-5618',
    '110647 : EQNX-VNB-USD-2802',
    '110648 : EQNX-VNB-USD-5301',
    '110649 : ACOM-VNB-USD-7406',
    '110650 : ACOM-VNB-USD-0302',
    '110651 : ZFRLTD-BNP-GBP-4017',
    '110652 : ZFRASL-BNP-GBP-3011',
    '110653 : VSUK-BNP-EUR-0041',
    '110654 : VTRA-BNP-USD-2023',
    '110655 : VTRA-BNP-USD-2015',
    '110656 : VTRA-BNP-GBP-2015',
    '110657 : KEYS-VNB-USD-8803',
    '110658 : KEYS-VNB-USD-7904',
    '110661 : QUAVUS-VNB-USD-9123',
    '110662 : SDS-BNP-GBP-1019',
    '110663 : IQ-TD-CAD-3998',
    '110664 : QUAVUK-BNP-GBP-6027',
    '110665 : KLPTKST-BNP-EUR-3010',
    '110666 : RMA-BNP-GBP-4016',
    '110667 : PRTCSSL-BS-USD-6009',
    '110668 : QUAVUK-GBP-Clearing',
    '110669 : QUAVUS-USD-Clearing',
    '110670 : QUAV-EUR-Clearing',
    '110671 : TNRM-VNB-USD-3905',
    '110672 : Sadie-BNP-AUD-0255',
    '110673 : QUAVUK-HSBC-GBP-3719',
    '110674 : QUAVUK-HSBC-GBP-3873',
    '110675 : QUAVUS-WFB-USD-2844',
    '110676 : QUAVUS-CBAN-USD-0188',
    '110677 : QUAV-HSBC-GBP-3719',
    '110678 : QUAV-HSBC-GBP-3873',
    '110679 : QUAV-WFB-USD-2844',
    '110680 : QUAV-CBAN-USD-0188',
    '110681 : PNPT-VNB-USD-6903',
    '110682 : SLNX-VNB-USD-0803',
    '110683 : QUAV-BNP-EUR-0352',
    '110684 : ADAT-BMO-USD-8593',
    '110685 : OCTV-TB-EUR-001B',
    '110686 : EXEECA-TD-CAD-2894',
    '110687 : MONANL-EUR-Clearing',
    '110688 : ICLGS-BNP-EUR-0101',
    '110689 : NBIS-TD-CAD-4250',
    '110690 : EXEE-VNB-USD-8903',
    '110691 : EXEEUS-VNB-USD-8605',
    '110692 : BLDS-WBO-AUD-4061',
    '110693 : EXEECN-CNCBI-CNY-7340',
    '110694 : ASP-VNB-USD-9803',
    '110695 : EXEE-RC-USD',
    '110696 : EXEEUS-OPEX-USD',
    '110697 : QUAV-BNP-USD-0546',
    '110698 : BLDS-BNP-AUD-0449',
    '110699 : KLPTKBV-BNP-EUR-9133',
    '110700 : PNPT-EB-USD-9789',
    '110701 : MDEB-BNP-SEK-0434',
    '110702 : DCS-VNB-USD-7802',
    '110703 : DCS-VNB-USD-3202',
    '110704 : PNPT-EB-USD-2358',
    '110705 : VGL-SSB-USD-4136',
    '110706 : VGL-VNB-USD-4707',
    '110707 : VGL-VNB-USD-0906',
    '110708 : BLDS-RC-AUD',
    '110709 : BLDS-OPEX-AUD',
    '110710 : P2C-EUR-CLEARING',
    '110711 : ICD-EUR-CLEARING',
    '110712 : CHRD-VNB-USD-8704',
    '110713 : CHRD-VNB-USD-3637',
    '110714 : CHRD-JPMCB-USD-1126',
    '110715 : CBTLLTD-BNP-GBP-5013',
    '110716 : INATI-HDFC-INR-3579',
    '110717 : QUAV-BNP-GBP-0643',
    '110718 : QUAV-BMO-USD-5275',
    '110719 : EXEE-TD-EUR-1338',
    '110720 : ADAT-BMO-USD-5321',
    '110721 : TMTI-BNP-EUR-7001',
    '110722 : EXEEIN-SCB-INR-5866',
    '110723 : EXEEIN-SCB-USD-5874',
    '110724 : UWARECA-CIBC-CAD-3118',
    '110726 : UWARECA-WFB-USD-9317',
    '110727 : UWARECA-WFB-USD-5251',
    '110728 : PNPT-VNB-USD-4808',
    '110729 : MSI-JPM-USD-6570',
    '110730 : GDCIN-SCB-USD-5947',
    '110731 : GDCIN-SCB-INR-5939',
    '110732 : VS-BNC-USD-1960',
    '110733 : SLNX-BOA-USD-8163',
    '110734 : VS-BMO-USD-5267',
    '110735 : MSI-RBC-USD-2271',
    '110736 : MWMG-BNP-EUR-7107',
    '110737 : MWMG-BNP-SEK-7123',
    '110738 : MWMG-SEB-SEK-9011',
    '110739 : MWMG-SEB-SEK-8669',
    '110740 : MWMG-SEB-EUR-9175',
    '110741 : MSI-RBC-CAD-6248',
    '110742 : MSI-RBC-CAD-5608',
    '110743 : MSI-RBC-USD-9865',
    '110744 : KIVU-TD-USD-5716',
    '110745 : Ampliphi-VNB-USD-1702',
    '110746 : MWMG-SEB-SEK-8650',
    '110747 : SKDA-BNP-GBP-0101',
    '110748 : ALESUS-CMA-USD-1776',
    '110749 : ALES-RBC-USD-8058',
    '110750 : ALES-RBC-CAD-6542',
    '110751 : ALES-CMA-USD-7483',
    '110752 : EXEEIR-BNP-EUR-0740',
    '110753 : CHQ-BNP-AUD-1225',
    '110754 : CHQ-BNP-NZD-1128',
    '110755 : CHQ-BNP-GBP-0837',
    '110756 : CHQ-BNP-USD-1031',
    '110757 : CHQ-BNP-CAD-0934',
    '110758 : VS-TD-USD-5848',
    '110759 : VS-TD-USD-5783',
    '110760 : VS-TD-USD-5775',
    '110761 : VS-TD-USD-5813',
    '110762 : VS-TD-USD-5805',
    '110763 : VS-TD-USD-5821',
    '110764 : VS-TD-USD-5791',
    '110765 : CHQ-BMO-USD-4840',
    '110766 : CHQ-BMO-USD-7305',
    '110767 : CARR-Share-CAD',
    '110768 : ASP-TD-USD-5899',
    '110769 : WSI-BMO-USD-7545',
    '110770 : WSI-BMO-USD-8663',
    '110771 : VS-BMO-USD-7156',
    '110772 : CHQ-BMO-USD-0131',
    '110773 : Sadie-BNP-CAD-0176',
    '110774 : Sadie-BNP-AUD-0273',
    '110775 : Sadie-BNP-GBP-0370',
    '110776 : Sadie-BNP-EUR-0467',
    '110777 : Sadie-BNP-USD-0564',
    '110778 : CORE-BMO-USD-7033',
    '110779 : CORE-BMO-USD-3404',
    '110780 : CHQ-PNP-EUR-1322',
    '110781 : KLPTKSAS-BOA-EUR-5017',
    '110782 : KEYB-BOA-EUR-1017',
    '110783 : Sadie-BNP-CAD-0176-INACTIVE',
    '110784 : VSUK-BOA-EUR-6012',
    '110785 : VSUK-BOA-USD-6038',
    '110786 : VSUK-BOA-GBP-6020',
    '110787 : VSFR-BOA-EUR-1762',
    '110788 : EFIN-BOA-EUR-1015',
    '110789 : VSIR-BOA-EUR-3013',
    '110790 : VSIR-BOA-USD-3021',
    '110791 : PGR-FCDQ-CAD-4201',
    '110792 : TBF-TD-USD-5961',
    '110793 : TBF-TD-CAD-6636',
    '110794 : ALARA-TD-CAD-6458',
    '110795 : ALARA-TD-USD-5910-Inactive',
    '110796 : ALARA-TD-USD-5910',
    '110797 : EDIE-TD-CAD-6431',
    '110798 : EDIE-TD-USD-5902',
    '110799 : CARR-TD-CAD-6776',
    '110800 : CARR-TD-USD-6003',
    '110801 : POLY-TD-USD-5996',
    '110802 : POLY-TD-CAD-6741',
    '110803 : Signiphi-BMO-USD-1758',
    '110804 : ASP-BMO-USD-1741-INACTIVE',
    '110805 : VS-BMO-USD-8014-INACTIVE',
    '110806 : JAZ-BMO-USD-2402',
    '110807 : JAZ-BMO-USD-7990',
    '110808 : PDAT-BMO-USD-2394',
    '110809 : PDAT-BMO-USD-7917',
    '110810 : BDST-TD-CAD-7233',
    '110811 : BDST-TD-USD-6089',
    '110812 : BDST-TD-USD-6100',
    '110813 : BDST-TD-CAD-7195',
    '110814 : PGR-TD-CAD-7144',
    '110815 : PRGTK-TD-CAD-7071',
    '110816 : PRGTK-TD-USD-6062',
    '110817 : LILEE-TD-CAD-7101',
    '110818 : LILEE-TD-USD-6070',
    '110819 : CHQ-BNP-GBP-9019',
    '110820 : CHQ-BNP-USD-9027',
    '110821 : VPHY-BOA-USD-6035',
    '110822 : CELTIN-FDRL-INR-9457',
    '110823 : CELT-BOI-EUR-8201',
    '110824 : VPAYAU-WBO-AUD-6062',
    '110825 : VPHY-BOA-USD-1228',
    '110826 : NOVA-TD-CAD-7055',
    '110827 : POLY-BMO-USD-1583',
    '110828 : Sadie-BNP-USD-0758',
    '110829 : Sadie-BNP-EUR-0661',
    '110830 : QRM-TD-CAD-7004',
    '110831 : FSA-UBS-EUR-2002',
    '110832 : VS-JPM-USD-0386',
    '110833 : KIDK-JPM-USD-0501',
    '110834 : KIDK-JPM-USD-0558',
    '110835 : ESGCAI-JPM-USD-9339',
    '110836 : ESGHLD-JPM-USD-0526',
    '110837 : VS-JPM-CAD-7048',
    '110838 : VS-JPM-USD-7049',
    '110839 : ESG-JPM-CAD-7051',
    '110840 : ESG-JPM-USD-7053',
    '110841 : ESGCAI-JPM-CAD-7054',
    '110842 : GFT-TD-CAD-8094',
    '110843 : ESGCAII-JPM-CAD-7050',
    '110844 : CLAIO-TD-CAD-8132',
    '110845 : GFT-TD-USD-6216',
    '110846 : CLAIO-TD-USD-6194',
    '110847 : SCT-VNB-USD-2110-Inactive',
    '110848 : ESGCAI-JPM-USD-2917',
    '110849 : QRMAV-TD-CAD-8248',
    '110850 : QRMACA-TD-CAD-8213',
    '110851 : QRMVINN-TD-CAD-8205',
    '110852 : VCORP-BOA-USD-2229',
    '110853 : NOVA-TD-USD-6291',
    '110854 : VS-BMO-USD-2919',
    '110855 : Aspire-BMO-USD-2943',
    '110856 : VS-BMO-USD-2935',
    '110857 : Aspire-BMO-USD-2984',
    '110858 : QRMACA-TD-CAD-8213-INACTIVE',
    '110859 : QRMACA-RBC-CAD-8738',
    '110860 : QRMAV-RBC-CAD-8142',
    '110861 : QRMVINN-RBC-CAD-9801',
    '110862 : QRMQIS-TD-USD-6224-inactive',
    '110863 : QRMQIS-TD-CAD-8191',
    '110864 : QRMQIS-TD-USD-6224',
    '110865 : BOLD-REVO-GBP-2190',
    '110866 : DGED-TD-CAD-6782',
    '110867 : QRMVINN-TD-CAD-6499',
    '110868 : QRMQITUS-TD-USD-2925',
    '110869 : FLUENT-TD-CAD-8922',
    '110870 : HELIOS-TD-CAD-8914',
    '110871 : DGED-CNB-USD-5475',
    '110872 : QRMQIS-RBC-CAD-4067',
    '110873 : QRMQIT-RBC-CAD-0537',
    '110874 : QRMQIT-RBC-CAD-0529',
    '110875 : QRMDM-RBC-USD-5187',
    '110876 : QRMDM-RBC-CAD-6641',
    '110877 : QRMQIS-RBC-USD-3232',
    '110878 : QRMQIS-RBC-CAD-0594',
    '110879 : DGED-TD-USD-2765',
    '110880 : DGED-TD-GBP-9182',
    '110881 : ALNC-WFB-USD-0720',
    '110882 : TNRM-JPM-USD-3999',
    '110883 : VPAY-JPM-USD-5025',
    '110884 : VPAY-JPM-USD-3879',
    '110885 : TNRM-JPM-USD-3917',
    '110886 : VPAY-JPM-USD-1315',
    '110887 : QRMDM-TD-USD-6232',
    '110888 : QRMDM-TD-CAD-8272',
    '110889 : Boolo-TD-CAD-8930',
    '110890 : CHN-BMO-USD-1591',
    '110891 : MBL-BMO-USD-1906',
    '110892 : CHN-BMO-USD-1898',
    '110893 : MBL-BMO-USD-1880',
    '110894 : VPAY-JPM-USD-3962',
    '110895 : ESGUSI-JPM-USD-5232',
    '110896 : Aspire-JPM-USD-5199',
    '110897 : Valsoft-JPM-USD-5276',
    '110898 : Boolo-TD-CAD-6348',
    '110899 : GDC-TD-USD-5678',
    '110900 : QRMQIS-TD-USD-3361',
    '110901 : QRMQIS-TD-USD-3379',
    '110902 : QRMDM-TD-USD-3387',
    '110903 : QRMDM-TD-USD-3395',
    '110904 : QRMVINN-TD-USD-3402',
    '110905 : PRTCGER-BOA-EUR-1015',
    '110906 : DGED-RBC-CAD-0321',
    '110907 : DGED-RBC-USD-2929',
    '110908 : PRTCSAS-BOA-EUR-1019',
    '110909 : Carla AI-BMO-USD-2984',
    '110910 : WOOD-BNP-EUR-7722',
    '110911 : DGEDUK-GBP-CLEARING',
    '110912 : QRMDM-CNB-USD-9295',
    '110913 : QRMDM-HSBC-USD-9295',
    '111003-1-ESP : Cash - Transit - Partners & Admin',
    '111003-2-ESP : Cash - Transit - Pending transactions',
    '111005-1-ESP : Petty Cash - EUR',
    '111005-2-ESP : Petty Cash - Other currencies',
    '120000-1-BEL : Creances diverses',
    '120000-1-ESP : Accounts Receivable (with effects)',
    '120000-1-FRA : Clients douteux ou litigieux',
    '120003-1-ESP : Allowance for Doubtful Accounts Business OP',
    '120003-2-ESP : Allowance for Doubtful Accounts Provisions',
    '120010 : Intercompany Due From: ASE Russia',
    '120011 : Intercompany Due From: ASE Portugal',
    '121000-1-BEL : Effets a payer',
    '121000-1-FRA : Clients - Factures a etablir',
    '130000-1-BEL : Charges a reporter',
    "130000-1-FRA : Charges constatees d'avance",
    '151000-1-BEL : Autres immobilisations corporelles-Amort contrat location',
    '151100-1-BEL : Autres immobilisations corporelles-Contrat location',
    '159002-1-BEL : Autres immo. corporelles-Ammortissement amenagent',
    '159102-1-BEL : Autres immo. corporelles-Autres immobilisations corporelles',
    '159102-1-FRA : Avances et acomptes verses sur immobilisations incorporelles',
    '159104-1-ESP : Other Installations',
    '164000-1-FRA : Immobilisations incorporelles en cours',
    '198002-1-SE : Tax account - System entity',
    '198002-2-SE : Tax account - Insight entity',
    '198002-3-SE : Other short-term receivables',
    '199002-1-FRA : Depreciations des autres immobilisations financieres',
    '199002-2-FRA : Titres de participation',
    '210000-1-ESP : Accounts Payable (with effects)',
    '211000-1-FRA : Fournisseurs',
    '211000-2-FRA : Rab rem rist a obtenir et autres avoirs non encore reçus',
    '220006-1-BEL : Office national de la Securite sociale',
    '220006-1-ESP : Payroll Liabilities - Anticipated PR',
    '220006-1-FRA : Personnel - Avances et acomptes',
    '220006-1-SE : Statutory social contrib. payable',
    '220006-10-FRA : IJSS - Autres organismes sociaux',
    '220006-2-BEL : Pecules de vacances',
    '220006-2-ESP : Other taxes payable - Paying Retentions',
    '220006-2-FRA : Personnel - Oppositions',
    '220006-2-SE : Short-term debts to employees',
    '220006-3-BEL : Remunerations',
    '220006-3-ESP : Payroll Liabilities - Social Security',
    '220006-3-FRA : Personnel - Autres charges a payer',
    '220006-3-SE : Accrued wages',
    '220006-4-FRA : Securite sociale',
    '220006-4-SE : Est. accrued social contrib.',
    '220006-5-FRA : Organismes sociaux - Autres charges a payer',
    '220006-5-SE : Accrued payroll tax on pension',
    '220006-6-FRA : Prelevements a la source (impot sur le revenu)',
    "220006-7-FRA : Comites d'entreprises d'etablissement",
    '220006-8-FRA : Caisse Malakoff - Mederic',
    '220006-9-FRA : Tickets restaurants',
    '220009-1-FRA : Organismes sociaux - Charges sociales sur conges a payer',
    '270001-1-SE : Deferred tax liability - System',
    '270001-2-SE : Deferred tax liability - Group',
    '270002-1-FRA : Etat - produits a recevoir',
    '271100-1-ESP : Other taxes payable - Miscellaneous',
    '271100-2-ESP : Other taxes payable - Fiscal',
    '271100-3-ESP : Other taxes payable - Executed Retentions',
    '271100-4-ESP : Liabilities for temporary differences taxable',
    '274101 : MPS BANCA',
    "276007-1-FRA : Taxes sur le chiffre d'affaires a regulariser ou en attente",
    "276007-2-FRA : Taxes sur le chiffre d'affaires sur factures a etablir",
    "276008-1-FRA : Taxes sur le chiffre d'affaires sur factures non parvenues",
    '276184-1-BEL : TVA a payer-Compte courant administration TVA',
    '276184-2-BEL : TVA a payer-TVA due cocontractant',
    '276184-3-BEL : TVA a payer-TVA a regulariser',
    '282000-1-ESP : Loans Payable Long Term with Credit Entities',
    '282000-2-ESP : Loans Payable Long Term',
    '282000-3-ESP : Loans Payable Short Term Provision',
    '282000-4-ESP : Loans Payable Short Term Credit entities',
    '282000-5-ESP : Loans Payable Short Term',
    '282000-6-ESP : Loans Payable Short Term Financial Leasing',
    '282000-7-ESP : Loans Payable Dividends',
    '282000-8-ESP : Loans Payable Short Term Credits',
    '282000-9-ESP : Loans Payable Equity',
    '283001 : Interco Allocation - Y & P NAVITRANS INTERNATIONAL NV',
    '283002 : Interco Allocation - Young & Partners Baltics UAB',
    '283003 : Interco Allocation - Young & Partners Scandinavia A/S',
    '283004 : Interco Allocation - Young & Partners France sarl',
    '283005 : Interco Allocation - H&L Australia Pty Ltd',
    '283006 : Interco Allocation - T-Innova Ingenieria Aplicada S.A.',
    '283007 : Interco Allocation - Video Stream Networks, S.L',
    '283008 : Interco Allocation - VSN North America Inc.',
    '283009 : Interco Allocation - TELEMATEL, S.L.',
    '283010 : Interco Allocation - TELEMATEL International S.L.U.',
    '283011 : Interco Allocation - SOFTMATELMexico SA de CV',
    '283012 : Interco Allocation - TELEMATEL PROYECTOS S.L.U.',
    '283013 : Interco Allocation - Ingenier√≠a Informatica Interactiva SL',
    '283014 : Interco Allocation - INPLAN GmbH',
    '283015 : Interco Allocation - Komexo B.V.',
    '283016 : Interco Allocation - MWM Group AB',
    '283017 : Interco Allocation - MWM System AB',
    '283018 : Interco Allocation - MWM Insight AB',
    '283019 : Interco Allocation - MWM System Inc',
    '283020 : Interco Allocation - MPS Monitor S.r.l.',
    '283021 : Interco Allocation - MPS Monitor UK Limited',
    '283022 : Interco Allocation - ASE Shanghai Automotive Consulting Ltd',
    '283023 : Interco Allocation - ASE Audit LLP',
    '283024 : Interco Allocation - ASE Automotive Services Private Limited',
    '283025 : Interco Allocation - ASE France SARL',
    '283026 : Interco Allocation - ASE Iberia - Consultoria e Gestao',
    '283027 : Interco Allocation - ASE Iberica Automotive Solutions SL',
    '283028 : Interco Allocation - ASE Italia SRL',
    '283029 : Interco Allocation - ASE Poland Sp. Z. o. o.',
    '283030 : Interco Allocation - ASE Professional Services Ltd',
    '283031 : Interco Allocation - Pimsoft S.P.A.',
    '283032 : Interco Allocation - Pimsoft Inc.',
    '283033 : Interco Allocation - Omicron Development LLC',
    '283034 : Interco Allocation - Octave',
    '283035 : Interco Allocation - Futura Soluzioni Informatiche S.r.l.',
    '283036 : Interco Allocation - P2C BEHEER B.V.',
    '283037 : Interco Allocation - I.C. Data B.V.',
    '283038 : Interco Allocation - Monaco B.V.',
    '283039 : Interco Allocation - Monaco Academy B.V.',
    '283040 : Interco Allocation - Planet Footprint Pty Ltd',
    '283041 : Interco Allocation - Planet Footprint LLC',
    '283042 : Interco Allocation - ServiceCentral Technologies, Inc.',
    '283043 : Interco Allocation - Manus France SARL',
    '283044 : Interco Allocation - Manus Deutschland GmbH',
    '283045 : Interco Allocation - Freicon Software GmBh',
    '283046 : Inter-division due to/from Apero R&C',
    '283047 : Inter-division due to/from Apero OPEX',
    '283048 : Inter-division due to/from Kivuto',
    '283049 : Interco Allocation - Datatrac',
    '283050 : Interco Allocation - PCR',
    '283051 : Interco Allocation - Tiger TMS',
    '283052 : Interco Allocation - Klopotek',
    '283053 : Interco Allocation - BDK',
    '283054 : Interco Allocation - Freicon Austria GmBh',
    '283055 : Interco Allocation - Thatcher',
    '283056 : Interco Allocation - SDS',
    '283057 : Interco Allocation - De-Rovick lnvestments Pty Ltd',
    '283058 : Interco Allocation - Mercury Press Pty Ltd',
    '283059 : Interco Allocation - Forms Express Pty Ltd',
    '283060 : Interco Allocation - LochSoft Pty Ltd',
    '283061 : Interco Allocation - LSCB Pty Ltd',
    '283062 : Interco Allocation - Lochsoft NZ Limited',
    '283063 : Interco Allocation - E-Finances',
    '283064 : Interco Allocation - Zafire Group Limited',
    '283065 : Interco Allocation - Zafire Limited',
    '283066 : Interco Allocation - Demand Bridge OPEX',
    '283067 : Interco Allocation - Demand Bridge Rev/Cogs',
    '283068 : Interco Allocation - ICL Inc.',
    '283069 : Interco Allocation - Virtual Trader Limited',
    '283070 : Interco Allocation - Microdeb AB',
    '283071 : Interco Allocation - Seekda',
    '283072 : Interco Allocation - Promoción Tecnológica Y Comercial S.A.',
    '283073 : Interco Allocation - Now Book It Pty Ltd',
    '283074 : Interco Allocation - Now Book It Limited',
    '283075 : Interco Allocation - Servico B.V.',
    '283076 : Interco Allocation - Progitek',
    '283077 : Interco Allocation - Cybertill Limited',
    '283078 : Interco Allocation - Aysling',
    '283079 : Interco Allocation - Anju Software Inc.',
    '283080 : Interco Allocation - Softlinx',
    '283081 : Interco Allocation - Cybertill Inc.',
    '283082 : Interco Allocation - Cybertill Pty Ltd',
    '283083 : Interco Allocation - IDGateway',
    '283084 : Interdiv Allocation - Aspire USA LLC - QUAVUS - OPEX',
    '283085 : Interdiv Allocation - CommSoft - 1301 QUAVUK – OPEX',
    '283086 : Interco Allocation - ICL Services De Mexico',
    '283087 : Interco Allocation - ICL Services Germany GmbH',
    '283088 : Interco Allocation - Biznews24.com, Inc.',
    '283089 : Interco Allocation - Key Business S.A.',
    '283090 : Interco Allocation - Virtual Trader Inc',
    '283091 : Interco Allocation - VHL Sistemas',
    '283092 : Interco Allocation - VGL - RC Inactive',
    '283093 : Interco Allocation - VGL - OPEX Inactive',
    '283094 : Interdiv Allocation - VGL - RC',
    '283095 : Interdiv Allocation - VGL - OPEX',
    '283096 : Interdiv Allocation - DCS - OPEX',
    '283097 : Interdiv Allocation - DCS - RC',
    '283098 : Interdiv Allocation - CHRD - RC',
    '283099 : Interdiv Allocation - CHRD - OPEX',
    '283100 : Interco Allocation - Edelweiss',
    '283101 : Interco Allocation - Pinpoint',
    '283102 : Interdiv Allocation - ASLNG - RC',
    '283103 : Interdiv Allocation - ASLNG - OPEX',
    '283996 : Intercompany Due To: Non-Integrated Subs to Subs',
    '283997 : Intercompany Due To: Non-Integrated Subs to Valsoft',
    '283999-1-FRA : Groupe',
    '310010-1-BEL : Capital non appele',
    '310010-1-FRA : Capital souscrit – appele verse',
    '310020-1-FRA : Primes de fusion',
    '310060-1-SE : Dev. cost reserve',
    '310060-2-SE : Retained earnings/loss',
    '310060-3-SE : Free share premium',
    '310080-1-SE : Shareholder contributions',
    '310080-2-SE : Creditor contrib. - SSI',
    '310080-3-SE : Merger result',
    "421000-1-FRA : Cpte pour enreg en cours d'ex les pdts exercices anterieurs",
    '513000-1-FRA : Divers',
    '522000-1-ESP : Professional Services COGS - 3rd party',
    '60411411 : Servizi infragruppo extra cee',
    '610000-1-BEL : Produits dexploitation divers H-QP personnel cheques Repas',
    '610000-1-ESP : Employee Benefits - Other social expenses',
    '610000-1-FRA : Cotisations aux caisses de retraites',
    '610000-1-SE : Car ins. & tax',
    '610000-10-BEL : Autres frais du personnel-Cheque repas',
    '610000-11-BEL : Autres frais du personnel-eco cheques',
    '610000-12-BEL : Charges fiscales dâ€™exploitation-Taxe de circulation',
    '610000-13-BEL : Services biens divers-Entretiens et reperations voitures',
    '610000-2-BEL : Produits dexploitation divers H-Recup. ATN voiture',
    '610000-2-ESP : Employee Benefits - Employees servicies',
    '610000-2-FRA : Variation provision charges sociale commissions',
    '610000-2-SE : Passenger car leasing',
    '610000-3-BEL : Produits dexploitation divers H-Recup PP General',
    '610000-3-FRA : Prestations directes',
    '610000-3-SE : Deductible congestion tax',
    '610000-4-BEL : Produits dexploit. div. H-Redistribution de charges sociale',
    '610000-4-FRA : Medecine du travail pharmacie',
    '610000-4-SE : Other car costs',
    '610000-5-BEL : Services et biens divers-Essence',
    '610000-5-FRA : Autres charges de personnel',
    '610000-5-SE : Company car benefit cost',
    '610000-6-BEL : Services et biens divers-Assurances voitures',
    '610000-6-FRA : Entretien et reparations sur biens immobiliers',
    '610000-6-SE : Offset for benefits',
    '610000-7-BEL : Cotisations patronales pour assurances sociales-ONSS',
    '610000-7-FRA : Locations mobilieres',
    '610000-7-SE : Employer contrib. on benefits',
    '610000-8-BEL : Autres frais du personnel-Assurance assistance juridique',
    '610000-8-FRA : Taxe sur les vehicules des societes',
    '610000-8-SE : Other personnel costs',
    '610000-9-BEL : Autres frais du perso.-Frais de deplace.-ATN veh personnel',
    '610013-1-SE : Special payroll tax',
    '610022-1-BEL : Remun. charges sociales pen-Var. prov. pecule de vacances',
    '610022-1-FRA : Conges payes',
    '610022-1-SE : Change in vacation pay debt',
    '610022-2-BEL : Remun. charges sociales pen-Pecule de vacances sortie',
    '610022-2-SE : Soc. contrib. on vacation debts',
    '610022-3-BEL : Remun. charge sociale pen-Pecule de vacance complementaire',
    '610102-1-FRA : Salaires appointements',
    '610102-1-SE : Salaries - employees',
    '610102-2-FRA : Production immobilisee',
    '610103 : Bonus Employees',
    '611000-1-ESP : Payment Processing fees - Provisions',
    '612000-1-FRA : Creances',
    '630000-1-ESP : Rent Expense - Miscellaneous',
    '630000-1-FRA : Charges locatives et de copropriete',
    '640002-1-FRA : Location logiciel crm-ines',
    '640002-2-FRA : Location logiciels internes',
    '650200-1-FRA : Sous-traitance generale',
    "670101-1-BEL : Charges fiscales d'exploitation-Taxe communales",
    "670101-2-BEL : Charges fiscales d'exploitation-Cotisation societe",
    '670102-1-SE : Non-deduct. membership fees',
    '670105-1-ESP : Office Expenses - Insurance',
    '670105-1-FRA : Fournitures administratives',
    '670105-2-ESP : Office Expenses - Utilities',
    "670105-2-FRA : Fournitures d'entretien et de petit equipement",
    "670105-3-FRA : Frais d'actes et de contentieux",
    '670105-4-FRA : Achats de materiel equipements et travaux',
    '670105-5-FRA : Documentation generale',
    '670108-1-BEL : Services et biens divers-Frais de Reception',
    '670108-1-FRA : Frais postaux',
    '680003-1-BEL : Services et biens divers-Meals and Entertainment-Belgique',
    '680003-1-SE : Non-deduct. entertainment',
    '680003-2-BEL : Services biens div.-Meals and Entertainment-Hors Belgique',
    '680004-1-SE : Taxable mileage reimbursements',
    "697004-1-FRA : Personnel detache ou prete a l'entreprise",
    '697012-1-FRA : Personnel detache ou prete a l entreprise',
    '699002-1-SE : Non-deduct. external costs',
    '699003-1-FRA : Participation des employeurs a la formation pro continue',
    '699003-2-FRA : Documentation technique',
    '820000-1-SE : FX diff. on short-term items',
    '830002-1-FRA : Interets des comptes courants et des depots crediteurs',
    '830004-1-ESP : Interest Income - Other operations',
    "890002-1-FRA : Produits des cessions d'elements d'actif",
    '890004-1-ESP : Other Expense - Losses from Tangible Assets',
    "890004-1-FRA : Droits d'enregistrement et de timbre",
    '890004-2-ESP : Other Expense - Losses on equity investments',
    '890009-1-ESP : Other grants, donations and legacies transferred to income',
    '890009-1-FRA : Transfert de charges transfer price',
    '890009-2-ESP : Income from debt securities',
    "890009-2-FRA : Subventions d'exploitation",
    '890009-3-ESP : Revenue from receivables',
    '890009-3-FRA : Autres produits financiers',
    '890009-4-ESP : Gains on valuation of financial instruments',
    '890009-5-ESP : Positive exchange rate differences',
    '890009-6-ESP : Other financial income',
    '890009-7-ESP : Gains on property, plant and equipment',
    '890009-8-ESP : Exceptional income',
    '890009-9-ESP : Reversal of impairment losses on trade receivables',
    '910004-1-ESP : Provision for Federal Tax - Other',
    '910004-2-ESP : Provision for Federal Tax - Negative Adj. IS',
    '950113-1-FRA : Taxes foncieres',
]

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
    err='' if data['balance'] is not None else f"Could not find ending balance in {bank} PDF."
    # Generic fallbacks for account/currency if parser missed them
    if not data.get('account'):
        m=re.search(r'(?:Account(?:\s+No(?:\.)?|\s+Number)?|Acct)[.:\s#]*([0-9X*•\-]{4,20})',txt,re.IGNORECASE)
        if m: data['account']=m.group(1).strip()
    if not data.get('currency'):
        m=re.search(r'\b(USD|EUR|GBP|CAD|AUD|CHF)\b',txt)
        if m: data['currency']=m.group(1)
    # Last resort currency defaults by bank
    BANK_CCY={'BOA':'USD','BMO':'CAD','BNP':'EUR','VNB':'USD','TD':'CAD'}
    if not data.get('currency'): data['currency']=BANK_CCY.get(bank,'USD')
    data['pdf_bytes']=pdf_bytes
    # Return partial data even on balance failure so account/currency/bank are preserved
    if err: return data,err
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

def _read_xml_lenient(b):
    # Strip undefined HTML entities (e.g. &nbsp;) that break strict XML parsing
    text=b.decode('utf-8',errors='replace')
    text=re.sub(r'&(?!amp;|lt;|gt;|quot;|apos;|#\d+;|#x[0-9a-fA-F]+;)\w+;',' ',text)
    root=ET.fromstring(text); rows=[]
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

def _read_html_table(b):
    from html.parser import HTMLParser
    class _P(HTMLParser):
        def __init__(self):
            super().__init__(convert_charrefs=True)
            self.rows=[]; self._row=None; self._cell=None
        def handle_starttag(self,tag,attrs):
            if tag=='tr': self._row=[]
            elif tag in('td','th') and self._row is not None: self._cell=''
        def handle_endtag(self,tag):
            if tag=='tr' and self._row is not None:
                if any(c for c in self._row): self.rows.append(self._row)
                self._row=None
            elif tag in('td','th') and self._row is not None and self._cell is not None:
                self._row.append(self._cell.strip() or None); self._cell=None
        def handle_data(self,data):
            if self._cell is not None: self._cell+=data
    p=_P(); p.feed(b.decode('utf-8',errors='replace')); return p.rows

def _read_xlsx(b,hints):
    wb=openpyxl.load_workbook(io.BytesIO(b),data_only=True)
    ws=next((wb[n] for n in hints if n in wb.sheetnames),wb.active)
    return [[c.value for c in row] for row in ws.iter_rows()]

def _get_rows(b,hints):
    # Strip UTF-8 BOM if present
    if b.startswith(b'\xef\xbb\xbf'): b=b[3:]
    # Handle UTF-16 encoded files
    if b[:2] in (b'\xff\xfe',b'\xfe\xff'):
        try: b=b.decode('utf-16',errors='replace').encode('utf-8')
        except Exception: pass
    sniff=b[:500]
    # Binary ZIP = real xlsx
    if b[:2]==b'PK': return _read_xlsx(b,hints)
    # Binary OLE2 = old binary .xls (try openpyxl, will fail gracefully)
    if b[:8]==b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1': return _read_xlsx(b,hints)
    is_text=(b'<?xml' in sniff or b'<Workbook' in sniff or
             b'<html' in sniff.lower() or b'<table' in sniff.lower())
    if not is_text:
        return _read_xlsx(b,hints)
    # Try 1: strict SpreadsheetML XML
    try: return _read_xml(b)
    except Exception: pass
    # Try 2: XML with HTML-entity cleanup
    try: return _read_xml_lenient(b)
    except Exception: pass
    # Try 3: HTML table parser (handles NetSuite HTML-as-XLS)
    try:
        rows=_read_html_table(b)
        if rows: return rows
    except Exception: pass
    # Try 4: openpyxl as last resort (works if file is actually xlsx despite text sniff)
    try: return _read_xlsx(b,hints)
    except Exception: pass
    raise ValueError(
        "Could not parse this file. Please export from NetSuite as Excel (.xlsx) instead of .xls and try again."
    )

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
                   bank_bal,rec_bal,gl_bal,currency,findings,preparer=''):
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
    ws.row_dimensions[row].height=14; row+=1

    # ── Preparer sign-off ────────────────────────────────────────────────────────
    ws.row_dimensions[row].height=10; row+=1
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'].value='PREPARER CERTIFICATION'; ws[f'A{row}'].font=_font(True,9,WHITE)
    ws[f'A{row}'].fill=_fill(NAVY); ws[f'A{row}'].alignment=_align('center','center')
    ws.row_dimensions[row].height=18; row+=1

    ws.cell(row,1,'Prepared by:').font=_font(True,9); ws.cell(row,1).fill=_fill(L_BLUE)
    ws.cell(row,1).alignment=_align('right','center')
    ws.cell(row,2,preparer or '').font=_font(False,11,NAVY)
    ws.cell(row,3,'Sign-off Date:').font=_font(True,9); ws.cell(row,3).fill=_fill(L_BLUE)
    ws.cell(row,3).alignment=_align('right','center')
    ws.cell(row,4,datetime.now().strftime('%B %d, %Y')).font=_font(False,10,NAVY)
    ws.row_dimensions[row].height=24; row+=1

    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'].value='✓  I certify that this reconciliation has been prepared accurately, reviewed, and is approved for filing.'
    ws[f'A{row}'].font=_font(True,9,GREEN_T); ws[f'A{row}'].fill=_fill(GREEN_B)
    ws[f'A{row}'].alignment=_align('center','center'); ws.row_dimensions[row].height=18; row+=1

    s_gold=_side('medium',GOLD)
    for r in range(row-3,row):
        for col in range(1,5):
            ws.cell(r,col).border=Border(left=_side('thin',M_GRAY),right=_side('thin',M_GRAY),
                                          top=_side('thin',M_GRAY),bottom=_side('thin',M_GRAY))
    ws.merge_cells(f'A{row}:D{row}'); ws[f'A{row}'].fill=_fill(GOLD); ws.row_dimensions[row].height=3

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

    raw_pdf=bank_data.get('pdf_bytes')
    if raw_pdf:
        try:
            import fitz
            from openpyxl.drawing.image import Image as XlImage
            doc=fitz.open(stream=raw_pdf,filetype='pdf')
            row+=2
            ws.merge_cells(f'A{row}:D{row}')
            ws[f'A{row}'].value='BANK STATEMENT — SOURCE DOCUMENT'
            ws[f'A{row}'].font=_font(True,10,WHITE); ws[f'A{row}'].fill=_fill(NAVY)
            ws[f'A{row}'].alignment=_align('center','center'); ws.row_dimensions[row].height=18
            row+=1
            TARGET_W=700
            for pg in range(len(doc)):
                page=doc[pg]
                pix=page.get_pixmap(dpi=120)
                scale=TARGET_W/pix.width
                img_w=TARGET_W; img_h=int(pix.height*scale)
                pix2=page.get_pixmap(matrix=fitz.Matrix(scale*120/72,scale*120/72))
                img_buf=io.BytesIO(pix2.tobytes('png'))
                img=XlImage(img_buf); img.width=img_w; img.height=img_h
                img.anchor=f'A{row}'; ws.add_image(img)
                rows_needed=max(1,int(img_h*72/96/15))+1
                for r in range(row,row+rows_needed): ws.row_dimensions[r].height=15
                row+=rows_needed+1
            doc.close()
        except Exception:
            pass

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

def _gl_sheet(ws,rows,account_name,as_of=''):
    # Columns: Account/Name | Date | Doc# | Memo | Currency | Debit | Credit | Balance
    COLS=[('Account/Name',28),('Date',14),('Document #',14),('Memo',36),
          ('Currency',10),('Debit',14),('Credit',14),('Balance',16)]
    ncols=len(COLS); end=get_column_letter(ncols)

    for ci,(hdr,w) in enumerate(COLS,1):
        ws.column_dimensions[get_column_letter(ci)].width=w

    # Build period label "December 2022 to {Month Year}"
    period_end=''
    if as_of:
        for fmt in ('%B %d, %Y','%b %d, %Y','%d-%b-%y','%m/%d/%Y','%Y-%m-%d','%d %B %Y','%B %d %Y'):
            try: dt=datetime.strptime(as_of.strip(),fmt); period_end=dt.strftime('%B %Y'); break
            except: pass
        if not period_end: period_end=as_of
    period_label=f'December 2022 to {period_end}' if period_end else 'December 2022'

    ws.merge_cells(f'A1:{end}1'); ws['A1'].fill=_fill(GOLD); ws.row_dimensions[1].height=3
    _banner(ws,2,end,f'GENERAL LEDGER  —  {account_name}',NAVY,WHITE,13,26)
    ws.merge_cells(f'A3:{end}3'); ws['A3'].fill=_fill(NAVY); ws.row_dimensions[3].height=3
    ws.merge_cells(f'A4:{end}4')
    c4=ws['A4']; c4.value=f'Period: {period_label}'
    c4.font=_font(True,9,NAVY); c4.fill=_fill(L_GRAY); c4.alignment=_align('center','center')
    ws.row_dimensions[4].height=14

    for ci,(hdr,_) in enumerate(COLS,1):
        c=ws.cell(5,ci,hdr); c.font=_font(True,9,WHITE); c.fill=_fill(BLUE)
        c.alignment=_align('center','center')
    ws.row_dimensions[5].height=16; ws.freeze_panes='A6'

    SKIP_VALS={'Valsoft Corporation Inc.','Valsoft General Ledger - Individual GL','Name (GL-style)',''}
    out=6

    for row_data in rows:
        if not any(v is not None for v in row_data): continue
        first=str(row_data[0] if row_data else '').strip()
        if any(kw in first for kw in ('General Holding','From Dec','From Jan','Name (GL')): continue
        if first in SKIP_VALS: continue
        # Skip total/formula rows
        if len(row_data)>22 and row_data[22]=='Total': continue

        def _g(i): return row_data[i] if i<len(row_data) else None
        raw_name=_g(0); raw_date=_g(1); raw_docnum=_g(3); raw_memo=_g(4)
        raw_currency=_g(20); raw_amount=_g(19); raw_balance=_g(21)
        if not any(v is not None for v in [raw_name,raw_date,raw_docnum,raw_memo,raw_amount,raw_balance]): continue

        debit_val=credit_val=bal_val=None
        if raw_amount is not None:
            try:
                amt=float(raw_amount)
                if amt>=0: debit_val=amt
                else: credit_val=abs(amt)
            except: pass
        if raw_balance is not None:
            try: bal_val=float(raw_balance)
            except: pass

        bg=L_GRAY if out%2==0 else WHITE

        c=ws.cell(out,1); c.fill=_fill(bg); c.font=_font(size=9)
        c.value=str(raw_name) if raw_name is not None else ''

        c=ws.cell(out,2); c.fill=_fill(bg); c.font=_font(size=9); c.alignment=_align('center')
        if raw_date: raw=str(raw_date); c.value=raw.split('T')[0] if 'T' in raw else raw
        else: c.value=''

        c=ws.cell(out,3); c.fill=_fill(bg); c.font=_font(size=9)
        c.value=str(raw_docnum) if raw_docnum is not None else ''

        c=ws.cell(out,4); c.fill=_fill(bg); c.font=_font(size=9)
        c.value=str(raw_memo) if raw_memo is not None else ''

        c=ws.cell(out,5); c.fill=_fill(bg); c.font=_font(size=9); c.alignment=_align('center')
        c.value=str(raw_currency) if raw_currency is not None else ''

        c=ws.cell(out,6); c.fill=_fill(bg)
        if debit_val is not None: c.value=debit_val; c.number_format='#,##0.00'; c.font=_font(size=9,color=GREEN_T)
        else: c.value=''; c.font=_font(size=9)

        c=ws.cell(out,7); c.fill=_fill(bg)
        if credit_val is not None: c.value=credit_val; c.number_format='#,##0.00'; c.font=_font(size=9,color=RED_T)
        else: c.value=''; c.font=_font(size=9)

        c=ws.cell(out,8); c.fill=_fill(bg)
        if bal_val is not None: c.value=bal_val; c.number_format='#,##0.00'; c.font=_font(size=9)
        else: c.value=''; c.font=_font(size=9)

        ws.row_dimensions[out].height=14; out+=1

    data_end=out-1  # last data row
    out+=1
    bal_col=get_column_letter(ncols)
    ws.merge_cells(f'A{out}:{get_column_letter(ncols-1)}{out}')
    ws[f'A{out}'].value='GL Ending Balance  ✓  Ties to REC Summary'
    ws[f'A{out}'].font=_font(True,10,WHITE); ws[f'A{out}'].fill=_fill(NAVY)
    ws[f'A{out}'].alignment=_align('right','center')
    c=ws.cell(out,ncols); c.value=f'=SUM({bal_col}6:{bal_col}{data_end})'
    c.number_format='#,##0.00'; c.font=_font(True,11,WHITE); c.fill=_fill(NAVY)
    ws.row_dimensions[out].height=24

def generate_excel(account_name,company,subsidiary,as_of,
                   bank_bal,rec_bal,gl_bal,currency='',
                   bank_data=None,rec_rows=None,gl_rows=None,preparer=''):
    findings=investigate(bank_bal,rec_bal,gl_bal,currency,rec_rows)
    wb=openpyxl.Workbook()
    ws1=wb.active; ws1.title='REC Summary'
    _summary_sheet(ws1,account_name,company,subsidiary,as_of,
                   bank_bal,rec_bal,gl_bal,currency or 'N/A',findings,preparer)
    ws2=wb.create_sheet('Bank Statement')
    if bank_data: _bank_sheet(ws2,bank_data,as_of)
    ws3=wb.create_sheet('Rec Detail')
    if rec_rows: _rec_detail_sheet(ws3,rec_rows,account_name)
    ws4=wb.create_sheet('General Ledger')
    if gl_rows: _gl_sheet(ws4,gl_rows,account_name,as_of)
    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf.getvalue(),findings

# ─── STREAMLIT UI ─────────────────────────────────────────────────────────────
st.set_page_config(page_title='Bank Reconciliation Suite',layout='wide',page_icon='🏦')

st.markdown("""
<style>
html,body,[class*="css"],.stMarkdown,.stText,label,p,div,input,select,textarea,button{
  font-family:'Segoe UI',-apple-system,BlinkMacSystemFont,sans-serif!important;}

[data-testid="stAppViewContainer"]{
  background:linear-gradient(160deg,#EEF2FA 0%,#F5F7FD 50%,#EAF0FB 100%)!important;
  min-height:100vh!important;}
[data-testid="stHeader"]{background:transparent!important;border:none!important;}
.block-container{padding-top:1.5rem!important;padding-bottom:4rem!important;max-width:1340px!important;}

[data-testid="stSidebar"]{
  background:linear-gradient(175deg,#0D1F3C 0%,#14294A 60%,#0F2244 100%)!important;
  border-right:1px solid rgba(201,168,76,0.25)!important;
  box-shadow:6px 0 32px rgba(0,0,0,0.18)!important;
  position:sticky!important;top:0!important;height:100vh!important;overflow-y:auto!important;}
[data-testid="stSidebar"]>div:first-child{
  position:sticky!important;top:0!important;height:100vh!important;overflow-y:auto!important;}
[data-testid="stSidebarCollapseButton"]{display:none!important;}
button[data-testid="baseButton-headerNoPadding"]{display:none!important;}
[data-testid="collapsedControl"]{display:none!important;}
[data-testid="stSidebar"] label,[data-testid="stSidebar"] p,
[data-testid="stSidebar"] span,[data-testid="stSidebar"] .stMarkdown{color:#A8C0DC!important;}

.stExpander{
  background:white!important;border-radius:18px!important;overflow:hidden!important;
  box-shadow:0 4px 24px rgba(20,41,90,0.10),0 1px 4px rgba(20,41,90,0.06)!important;
  border:1px solid rgba(200,215,240,0.8)!important;margin-bottom:1.25rem!important;
  transition:box-shadow .2s,transform .2s!important;}
.stExpander:hover{
  box-shadow:0 8px 36px rgba(20,41,90,0.15)!important;transform:translateY(-1px)!important;}
.stExpander>details>summary{
  background:linear-gradient(135deg,#14294A 0%,#1E478A 100%)!important;
  color:white!important;font-weight:700!important;font-size:0.95rem!important;
  letter-spacing:0.2px!important;padding:1.1rem 1.6rem!important;border:none!important;
  border-left:4px solid #C9A84C!important;}
.stExpander>details>summary:hover{
  background:linear-gradient(135deg,#0F1F38 0%,#183A78 100%)!important;}
.stExpander>details[open]>summary{border-bottom:2px solid rgba(201,168,76,0.4)!important;}
.stExpander>details>div{padding:1.6rem!important;background:white!important;}
.stExpander .stExpander{
  background:#F6F9FF!important;border:1.5px solid #CDD9EF!important;
  box-shadow:0 2px 8px rgba(20,41,90,0.06)!important;}
.stExpander .stExpander>details>summary{
  background:linear-gradient(135deg,#1E478A,#2E6AC8)!important;
  font-size:0.84rem!important;padding:0.7rem 1.1rem!important;border-left:3px solid #C9A84C!important;}

div[data-testid="stFileUploader"]{
  background:linear-gradient(135deg,#F5F9FF,#EDF3FF)!important;
  border:2px dashed #A4BCE0!important;border-radius:14px!important;
  padding:0.8rem!important;transition:all .22s!important;}
div[data-testid="stFileUploader"]:hover{
  border-color:#C9A84C!important;background:linear-gradient(135deg,#EBF2FF,#DDE9FF)!important;
  box-shadow:0 0 0 3px rgba(201,168,76,0.12)!important;}
div[data-testid="stFileUploader"] label{
  font-weight:700!important;font-size:0.73rem!important;
  color:#14294A!important;text-transform:uppercase!important;letter-spacing:1px!important;}

.stButton>button[kind="primary"]{
  background:linear-gradient(135deg,#14294A 0%,#1E478A 100%)!important;
  color:white!important;border:none!important;border-radius:12px!important;
  padding:0.8rem 2.8rem!important;font-size:1rem!important;
  font-weight:700!important;letter-spacing:0.4px!important;
  box-shadow:0 6px 24px rgba(20,41,74,0.38)!important;transition:all .2s!important;}
.stButton>button[kind="primary"]:hover{
  transform:translateY(-2px)!important;box-shadow:0 10px 36px rgba(20,41,74,0.48)!important;}

.stButton>button[kind="secondary"]{
  background:white!important;color:#14294A!important;
  border:1.5px solid #C2D2EC!important;border-radius:10px!important;
  font-weight:600!important;letter-spacing:0.2px!important;
  box-shadow:0 2px 10px rgba(20,41,90,0.08)!important;transition:all .18s!important;}
.stButton>button[kind="secondary"]:hover{
  border-color:#1E478A!important;background:#EBF2FF!important;
  box-shadow:0 4px 18px rgba(20,41,90,0.14)!important;transform:translateY(-1px)!important;}

.stDownloadButton>button{
  background:linear-gradient(135deg,#0A4F38 0%,#0D7A58 100%)!important;
  color:white!important;border:none!important;border-radius:12px!important;
  font-weight:700!important;font-size:0.95rem!important;padding:0.75rem 2rem!important;
  box-shadow:0 5px 20px rgba(10,79,56,0.38)!important;transition:all .2s!important;}
.stDownloadButton>button:hover{
  transform:translateY(-2px)!important;box-shadow:0 8px 28px rgba(10,79,56,0.48)!important;}

[data-testid="stTextInput"]>div>div>input,
[data-testid="stNumberInput"] input{
  border:1.5px solid #CDDAEE!important;border-radius:10px!important;
  background:white!important;font-size:0.92rem!important;
  color:#14294A!important;padding:0.55rem 0.85rem!important;
  box-shadow:0 1px 4px rgba(20,41,90,0.06)!important;transition:all .18s!important;}
[data-testid="stTextInput"]>div>div>input:focus,
[data-testid="stNumberInput"] input:focus{
  border-color:#1E478A!important;
  box-shadow:0 0 0 3px rgba(30,71,138,0.12)!important;outline:none!important;}

[data-testid="stSelectbox"]>div>div{
  border:1.5px solid #CDDAEE!important;border-radius:10px!important;
  background:white!important;box-shadow:0 1px 4px rgba(20,41,90,0.06)!important;
  transition:all .18s!important;}
[data-testid="stSelectbox"]>div>div:focus-within{
  border-color:#1E478A!important;box-shadow:0 0 0 3px rgba(30,71,138,0.12)!important;}
[data-testid="stSelectbox"] label{
  font-weight:600!important;font-size:0.73rem!important;color:#4A6A9A!important;
  text-transform:uppercase!important;letter-spacing:0.8px!important;}
[data-testid="stTextInput"] label,[data-testid="stNumberInput"] label{
  font-weight:600!important;font-size:0.73rem!important;color:#4A6A9A!important;
  text-transform:uppercase!important;letter-spacing:0.8px!important;}

[data-testid="stProgressBar"]>div>div{
  background:linear-gradient(90deg,#8B6914,#C9A84C,#E8C96A)!important;}
hr{border:none!important;border-top:1.5px solid #D8E5F5!important;margin:1.5rem 0!important;}
[data-testid="stAlert"]{border-radius:12px!important;}
.stCaption{color:#6A82A8!important;font-size:0.80rem!important;}
.stDataFrame{border-radius:14px!important;overflow:hidden!important;
  box-shadow:0 4px 20px rgba(20,41,90,0.10)!important;}
[data-testid="stCheckbox"] span{color:#14294A!important;font-weight:500!important;}
div[data-testid="metric-container"]{
  background:white!important;border-radius:16px!important;padding:1.4rem 1.2rem!important;
  box-shadow:0 4px 20px rgba(20,41,90,0.10)!important;
  border:1px solid #E2EAF6!important;border-left:5px solid #C9A84C!important;
  transition:transform .15s,box-shadow .15s!important;}
div[data-testid="metric-container"]:hover{
  transform:translateY(-2px)!important;box-shadow:0 8px 32px rgba(20,41,90,0.16)!important;}
[data-testid="stSelectbox"]{margin-bottom:0.3rem!important;}
::-webkit-scrollbar{width:6px;height:6px;}
::-webkit-scrollbar-track{background:#EEF2FA;}
::-webkit-scrollbar-thumb{background:rgba(201,168,76,0.4);border-radius:3px;}
::-webkit-scrollbar-thumb:hover{background:rgba(201,168,76,0.65);}
</style>
""",unsafe_allow_html=True)

# ── Sidebar checklist ─────────────────────────────────────────────────────────
with st.sidebar:
    # Title bar
    st.markdown("""
<div style="padding:1.1rem 0.75rem 0.6rem;">
  <div style="display:flex;align-items:center;gap:0.65rem;padding-bottom:1rem;
    margin-bottom:0.2rem;border-bottom:1px solid rgba(201,168,76,0.22);">
    <div style="width:30px;height:30px;border-radius:8px;flex-shrink:0;
      background:rgba(201,168,76,0.14);border:1px solid rgba(201,168,76,0.32);
      display:flex;align-items:center;justify-content:center;
      font-size:0.85rem;color:#C9A84C;">&#9776;</div>
    <div>
      <div style="color:#C9A84C;font-weight:800;font-size:0.68rem;
        letter-spacing:2.2px;text-transform:uppercase;">Workflow Guide</div>
      <div style="color:#4a6a8a;font-size:0.6rem;letter-spacing:1px;
        text-transform:uppercase;margin-top:2px;">Bank Rec Checklist</div>
    </div>
  </div>
</div>
""", unsafe_allow_html=True)

    # ── Section 1: VBS Reconciliation Suite ───────────────────────────────────
    st.markdown("""
<div style="margin:0.4rem 0.75rem 0.7rem;padding:0.45rem 0.8rem;
  background:rgba(59,130,246,0.10);border-left:3px solid #3B82F6;border-radius:0 8px 8px 0;">
  <span style="color:#60A5FA;font-weight:800;font-size:0.66rem;
    letter-spacing:2px;text-transform:uppercase;">1 &mdash; VBS Rec Suite</span>
</div>
""", unsafe_allow_html=True)
    _vbs_steps = [
        ("vbs_1", "Upload Bank Statement",
         "Upload the bank statement PDF into the app below.",
         None, None),
        ("vbs_2", "Download & Upload Rec Details",
         "Export the Reconciliation Detail report from NetSuite, then upload it to the app.",
         "https://4863139.app.netsuite.com/app/reporting/reportrunner.nl?cr=-119&whence=&siaT=1784144558146&siaWhc=%2Ferp%2Fbankrec%2Fedit%2Fbankrec.nl&siaPs=0&siaPfx=&siaQ=reconciliation+de&siaNv=ps",
         "Open Rec Detail Report"),
        ("vbs_3", "Download & Upload General Ledger",
         "Export the GL report from NetSuite, then upload it to the app.",
         "https://4863139.app.netsuite.com/app/reporting/reportrunner.nl?cr=1302&reload=T&whence=&siaT=1784144639835&siaWhc=%2Fapp%2Freporting%2Freportrunner.nl&siaNv=sc",
         "Open GL Report"),
        ("vbs_4", "Select Account & Bank",
         "Choose the GL account and bank from the dropdowns. Enter the subsidiary name.",
         None, None),
        ("vbs_5", "Verify Balances Match",
         "Confirm Bank Balance equals the GL Balance. Investigate any variance before proceeding.",
         None, None),
    ]
    for _key, _title, _desc, _link, _link_label in _vbs_steps:
        if f'chk_{_key}' not in st.session_state:
            st.session_state[f'chk_{_key}'] = False
        st.checkbox(_title, key=f'chk_{_key}')
        if _link:
            st.markdown(
                f'<a href="{_link}" target="_blank" style="display:inline-flex;align-items:center;'
                f'gap:3px;margin:-4px 0 4px 1.6rem;color:#60A5FA;font-size:0.63rem;font-weight:600;'
                f'text-decoration:none;background:rgba(59,130,246,0.10);'
                f'border:1px solid rgba(59,130,246,0.28);border-radius:4px;padding:1px 7px;">'
                f'&#8599; {_link_label}</a>',
                unsafe_allow_html=True)
        st.caption(_desc)

    # ── Section 3: Final Step ──────────────────────────────────────────────────
    st.markdown("""
<div style="margin:0.4rem 0.75rem 0.7rem;padding:0.45rem 0.8rem;
  background:rgba(5,150,105,0.10);border-left:3px solid #059669;border-radius:0 8px 8px 0;">
  <span style="color:#34D399;font-weight:800;font-size:0.66rem;
    letter-spacing:2px;text-transform:uppercase;">2 &mdash; Final Step</span>
</div>
""", unsafe_allow_html=True)
    _final_steps = [
        ("fin_1", "Sign Off",
         "Enter your name in the Prepared By field and tick the Sign Off checkbox."),
        ("fin_2", "Generate & Download Report",
         "Click Generate Reconciliation, then download the Excel output."),
        ("fin_3", "File the Report",
         "Save the Excel file to the shared drive under the correct period folder."),
    ]
    for _key, _title, _desc in _final_steps:
        if f'chk_{_key}' not in st.session_state:
            st.session_state[f'chk_{_key}'] = False
        st.checkbox(_title, key=f'chk_{_key}')
        st.caption(_desc)
    st.markdown("<div style='height:1rem'></div>", unsafe_allow_html=True)

# ── App Header ────────────────────────────────────────────────────────────────
st.markdown("""
<div style="border-radius:20px;margin-bottom:1.75rem;overflow:hidden;position:relative;
  background:linear-gradient(135deg,#0D1F3C 0%,#14294A 45%,#0D2A50 100%);
  box-shadow:0 10px 48px rgba(10,20,50,0.30);">
  <div style="position:absolute;inset:0;pointer-events:none;
    background-image:radial-gradient(circle,rgba(201,168,76,0.07) 1px,transparent 1px);
    background-size:26px 26px;"></div>
  <div style="height:4px;background:linear-gradient(90deg,#8B6914,#C9A84C,#E8C96A,#C9A84C,#8B6914);"></div>
  <div style="padding:1.8rem 2.4rem;display:flex;align-items:center;justify-content:space-between;position:relative;">
    <div style="display:flex;align-items:center;gap:1.3rem;">
      <div style="width:62px;height:62px;flex-shrink:0;border-radius:16px;
        background:linear-gradient(135deg,#8B6914,#C9A84C,#E8C96A);
        display:flex;align-items:center;justify-content:center;
        font-weight:900;font-size:1.25rem;color:#0D1F3C;letter-spacing:-0.5px;
        box-shadow:0 6px 24px rgba(201,168,76,0.45);">VS</div>
      <div>
        <div style="display:flex;align-items:baseline;gap:0.5rem;">
          <span style="color:white;font-size:1.8rem;font-weight:800;letter-spacing:-0.5px;line-height:1.1;">Bank Reconciliation</span>
          <span style="color:#C9A84C;font-size:1.8rem;font-weight:300;letter-spacing:-0.5px;line-height:1.1;">Suite</span>
        </div>
        <div style="color:#4A72A0;font-size:0.75rem;margin-top:0.4rem;letter-spacing:1.8px;text-transform:uppercase;">
          Valsoft Corporation &nbsp;&middot;&nbsp; Automated Multi-Bank Reconciliation</div>
      </div>
    </div>
    <div style="background:rgba(201,168,76,0.12);border:1px solid rgba(201,168,76,0.3);
      border-radius:30px;padding:0.45rem 1.2rem;display:flex;align-items:center;gap:0.5rem;">
      <div style="width:6px;height:6px;border-radius:50%;background:#C9A84C;"></div>
      <span style="color:#C9A84C;font-size:0.7rem;font-weight:700;letter-spacing:1.8px;text-transform:uppercase;">Finance Operations</span>
    </div>
  </div>
  <div style="height:1px;background:linear-gradient(90deg,transparent,rgba(201,168,76,0.3),transparent);"></div>
</div>
""",unsafe_allow_html=True)

if 'n_accounts' not in st.session_state: st.session_state.n_accounts=1

if st.button('＋  Add Account',use_container_width=False,type='secondary'): st.session_state.n_accounts+=1

st.markdown("<div style='height:0.75rem'></div>",unsafe_allow_html=True)

accounts=[]
for i in range(st.session_state.n_accounts):
    acct_options=['— Select account —']+BANK_ACCOUNTS
    acct_sel=st.selectbox(f'Account {i+1}',acct_options,key=f'name_{i}',
                           help='Type to search by GL code or account name')
    name='' if acct_sel=='— Select account —' else acct_sel
    _exp_label=name if name else f'Account {i+1}'
    with st.expander(f'  {_exp_label}',expanded=(i==0)):
        f1,f2,f3=st.columns(3)
        pdf_file=f1.file_uploader('🏦  Bank Statement PDF',type=['pdf'],key=f'pdf_{i}',
                                   help='Download from your bank portal')

        rec_file=f2.file_uploader('📋  Rec Detail  (NetSuite XLS)',type=['xls','xlsx'],key=f'rec_{i}',
                                   help='Export from NetSuite Reconciliation Detail report')
        f2.markdown('<a href="https://4863139.app.netsuite.com/app/reporting/reportrunner.nl?cr=-119&whence=" target="_blank" style="font-size:0.75rem;color:#2E75B6;">↗ Open Rec Detail report in NetSuite</a>',unsafe_allow_html=True)
        gl_file =f3.file_uploader('📒  GL Individual  (NetSuite XLS)',type=['xls','xlsx'],key=f'gl_{i}',
                                   help='Export from NetSuite Individual GL report')
        f3.markdown('<a href="https://4863139.app.netsuite.com/app/reporting/reportrunner.nl?cr=1302&reload=T&whence=&siaT=1784144639835&siaWhc=%2Fapp%2Freporting%2Freportrunner.nl&siaNv=sc" target="_blank" style="font-size:0.75rem;color:#2E75B6;">↗ Open GL Individual report in NetSuite</a>',unsafe_allow_html=True)

        c2,c3=st.columns([1,2])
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
                         'manual_bal':manual_bal if use_override else None})

st.markdown("<div style='height:0.5rem'></div>",unsafe_allow_html=True)

# ── Preparer Sign-Off ─────────────────────────────────────────────────────────
st.markdown("""
<div style="border-radius:18px;overflow:hidden;margin-bottom:1rem;
  background:white;
  box-shadow:0 4px 20px rgba(20,41,90,0.10);border:1px solid #E2EAF6;">
  <div style="padding:0.9rem 1.6rem;border-left:3px solid #C9A84C;
    display:flex;align-items:center;gap:0.75rem;
    border-bottom:1px solid rgba(201,168,76,0.12);">
    <div style="width:7px;height:7px;border-radius:50%;background:#C9A84C;flex-shrink:0;"></div>
    <span style="color:#14294A;font-weight:700;font-size:0.82rem;
      letter-spacing:1.5px;text-transform:uppercase;">Preparer Sign-Off</span>
  </div>
  <div style="padding:0.4rem 1.2rem 0.2rem;"></div>
</div>
""",unsafe_allow_html=True)

cert_col1, cert_col2 = st.columns([2,1])
with cert_col1:
    preparer_name = st.text_input('Prepared by',placeholder='Full name (e.g. Matthew Shamoon)',
                                   key='preparer_name',
                                   help='Your name will appear on all generated reconciliation reports.')
with cert_col2:
    st.markdown("<div style='height:1.85rem'></div>",unsafe_allow_html=True)
    certified = st.checkbox('Sign Off', key='certified')

st.markdown("""
<div style="border-radius:14px;padding:1rem 1.5rem;margin:0.5rem 0 0.75rem;
  background:white;
  box-shadow:0 2px 12px rgba(20,41,90,0.08);
  display:flex;align-items:center;gap:1rem;">
  <div style="width:4px;height:36px;border-radius:2px;flex-shrink:0;
    background:linear-gradient(180deg,#C9A84C,#3B82F6);"></div>
  <div>
    <div style="color:#14294A;font-weight:700;font-size:0.88rem;letter-spacing:0.2px;">Ready to Reconcile</div>
    <div style="color:#6A82A8;font-size:0.76rem;margin-top:2px;">Upload all required files above, then click Generate to produce the reconciliation workbooks.</div>
  </div>
</div>
""",unsafe_allow_html=True)

if st.button('⚙️  Generate Reconciliations',type='primary'):
    results,errors=[],[]
    bar=st.progress(0,text='Initialising...')

    for i,acct in enumerate(accounts):
        label=acct['name'] or f'Account {i+1}'

        if not all([acct['pdf'],acct['rec'],acct['gl']]):
            errors.append(f'**{label}**: Missing files — upload all 3.'); continue

        acct['pdf'].seek(0)
        bank_data,err=extract_bank_data(acct['pdf'].read(),acct['bank'])
        if err and acct.get('manual_bal') is None: errors.append(f'**{label}** (PDF): {err}'); continue
        if bank_data is None: bank_data={}
        # Fill in bank name and currency from UI selection when parser missed them
        _BANK_CCY={'BOA':'USD','BMO':'CAD','BNP':'EUR','VNB':'USD','TD':'CAD'}
        ui_bank=acct['bank'] if acct['bank']!='Auto-detect' else ''
        if not bank_data.get('bank') and ui_bank: bank_data['bank']=ui_bank
        if not bank_data.get('currency'):
            bank_data['currency']=_BANK_CCY.get(bank_data.get('bank',''),'USD')
        # Account number: try to extract digits from PDF filename as last resort
        if not bank_data.get('account'):
            m=re.search(r'\d{4,}',acct['pdf'].name or '')
            if m: bank_data['account']=m.group(0)
        if acct.get('manual_bal') is not None: bank_data['balance']=acct['manual_bal']

        try:
            rec_bal,as_of,acc_name,rec_rows=parse_rec_detail(acct['rec'].read())
        except Exception as _e:
            errors.append(f'**{label}** (Rec Detail): Parse error — {_e}. Export from NetSuite as .xlsx and retry.'); continue
        if rec_bal is None: errors.append(f'**{label}** (Rec Detail): Could not extract balance.'); continue

        try:
            gl_bal,err,gl_rows=parse_gl(acct['gl'].read(),as_of)
        except Exception as _e:
            errors.append(f'**{label}** (GL): Parse error — {_e}. Export from NetSuite as .xlsx and retry.'); continue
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
            currency=currency,bank_data=bank_data,rec_rows=rec_rows,gl_rows=gl_rows,
            preparer=st.session_state.get('preparer_name',''))

        all_ok=all(f['status'] in ('MATCH','NM') for f in findings)
        results.append({'name':label,'excel':excel,'bank':bank_data['balance'],
                        'rec':rec_bal,'gl':gl_bal,'findings':findings,'currency':currency,
                        'as_of':as_of,'bank_name':bank_data.get('bank',''),'subsidiary':acct['sub']})
        bar.progress((i+1)/len(accounts),text=f'✓  {label}')

    bar.empty()
    for err in errors: st.error(err)

    if results:
        # Parse period label from as_of
        def _period_label(as_of_str):
            for fmt in ('%B %d, %Y','%b %d, %Y','%m/%d/%Y','%Y-%m-%d','%d-%b-%y','%d %B %Y'):
                try: return datetime.strptime(as_of_str.strip(),fmt).strftime('%B %Y')
                except: pass
            return as_of_str or 'Unknown'
        # ── Save archive files and record filename in tracker ─────────────────
        _ts = datetime.now().strftime('%Y%m%d_%H%M%S')
        _archive_filenames = {}
        for _r in results:
            _safe = re.sub(r'[^\w\-]', '_', _r['name'])
            _fname = f"Rec_{_safe}_{_ts}.xlsx"
            _archive_filenames[_r['name']] = _fname
            try: (REPORTS_DIR / _fname).write_bytes(_r['excel'])
            except: pass

        tracker_entries=[{
            'timestamp':datetime.now().isoformat(timespec='seconds'),
            'period':_period_label(r.get('as_of','')),
            'account':r['name'],'bank_name':r.get('bank_name',''),
            'subsidiary':r.get('subsidiary',''),
            'bank_balance':r['bank'],'gl_balance':r['gl'],'rec_balance':r['rec'],
            'currency':r['currency'],
            'status':'MATCH' if all(f['status'] in ('MATCH','NM') for f in r['findings']) else 'VARIANCE',
            'preparer':st.session_state.get('preparer_name',''),
            'archive_file':_archive_filenames.get(r['name'],''),
        } for r in results]
        _save_tracker(tracker_entries)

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

        st.markdown("""<div style="color:#14294A;font-size:1rem;font-weight:800;letter-spacing:0.2px;margin:1.2rem 0 0.5rem;padding-left:2px;">
  <span style="color:#C9A84C;margin-right:6px;">▎</span>Reconciliation Summary</div>""",unsafe_allow_html=True)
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
            st.markdown("""<div style="color:#14294A;font-size:1rem;font-weight:800;margin:1rem 0 0.5rem;padding-left:2px;">
  <span style="color:#C9A84C;margin-right:6px;">▎</span>Investigation Required</div>""",unsafe_allow_html=True)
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

# ── RECONCILIATION TRACKER ─────────────────────────────────────────────────────
st.markdown("<div style='height:2rem'></div>",unsafe_allow_html=True)
st.markdown("""
<div style="position:relative;border-radius:20px;overflow:hidden;margin-bottom:1.25rem;
  background:linear-gradient(135deg,#0D1F3C 0%,#14294A 60%,#0D2A50 100%);
  box-shadow:0 8px 32px rgba(20,41,90,0.18);">
  <div style="position:absolute;inset:0;pointer-events:none;
    background-image:radial-gradient(circle,rgba(201,168,76,0.06) 1px,transparent 1px);
    background-size:24px 24px;"></div>
  <div style="height:2px;background:linear-gradient(90deg,transparent,#8B6914,#C9A84C,#E8C96A,#C9A84C,#8B6914,transparent);"></div>
  <div style="padding:1.3rem 2rem;display:flex;align-items:center;gap:1.2rem;position:relative;">
    <div style="width:46px;height:46px;border-radius:12px;flex-shrink:0;
      background:rgba(201,168,76,0.12);border:1px solid rgba(201,168,76,0.3);
      display:flex;align-items:center;justify-content:center;font-size:1.2rem;">📊</div>
    <div>
      <div style="color:white;font-weight:800;font-size:1.05rem;letter-spacing:0.2px;">
        Reconciliation Tracker</div>
      <div style="color:#4A72A0;font-size:0.68rem;margin-top:3px;letter-spacing:2px;text-transform:uppercase;">
        Valsoft Corporation · Historical Reconciliation Log</div>
    </div>
  </div>
</div>
""",unsafe_allow_html=True)

import pandas as pd
_hist=_load_tracker()
if not _hist:
    st.markdown("""
<div style="border-radius:16px;padding:2.5rem;text-align:center;
  background:white;
  box-shadow:0 4px 24px rgba(20,41,90,0.10);">
  <div style="font-size:2.5rem;margin-bottom:0.75rem;opacity:0.5;">📋</div>
  <div style="color:#14294A;font-weight:700;font-size:0.95rem;letter-spacing:0.2px;">No reconciliations recorded yet</div>
  <div style="color:#6A82A8;font-size:0.80rem;margin-top:0.4rem;">
    Generate your first reconciliation above to start tracking.</div>
</div>""",unsafe_allow_html=True)
else:
    _df=pd.DataFrame(_hist)
    _df['timestamp']=pd.to_datetime(_df['timestamp'])
    _df=_df.sort_values('timestamp',ascending=False)

    # ── Summary stats ──────────────────────────────────────────────────────────
    _periods=_df['period'].unique().tolist()
    _latest_period=_periods[0] if _periods else ''
    _this=_df[_df['period']==_latest_period]
    _total=len(_df); _matched=(_df['status']=='MATCH').sum(); _variances=(_df['status']=='VARIANCE').sum()
    _this_total=len(_this); _this_matched=(_this['status']=='MATCH').sum()

    # ── KPI cards (custom HTML) ────────────────────────────────────────────────
    _var_color='#f87171' if int(_variances)>0 else '#34d399'
    _var_glow='rgba(248,113,113,0.25)' if int(_variances)>0 else 'rgba(52,211,153,0.15)'
    _var_border='rgba(248,113,113,0.3)' if int(_variances)>0 else 'rgba(52,211,153,0.25)'
    st.markdown(f"""
<div style="display:grid;grid-template-columns:repeat(4,1fr);gap:1rem;margin:1.25rem 0 1.75rem;">
  <div style="border-radius:16px;padding:1.5rem 1.6rem;
    background:white;
    box-shadow:0 4px 24px rgba(20,41,90,0.10);
    border-top:3px solid #3B82F6;transition:transform .2s;">
    <div style="color:#6A82A8;font-size:0.63rem;text-transform:uppercase;letter-spacing:1.8px;font-weight:700;margin-bottom:0.8rem;">All-Time Total</div>
    <div style="color:#14294A;font-size:2.8rem;font-weight:800;line-height:1;letter-spacing:-1px;">{_total}</div>
    <div style="color:#8BAFD0;font-size:0.70rem;margin-top:0.4rem;letter-spacing:0.3px;">Reconciliations</div>
  </div>
  <div style="border-radius:16px;padding:1.5rem 1.6rem;
    background:white;
    box-shadow:0 4px 24px rgba(20,41,90,0.10);
    border-top:3px solid #C9A84C;">
    <div style="color:#6A82A8;font-size:0.63rem;text-transform:uppercase;letter-spacing:1.8px;font-weight:700;margin-bottom:0.8rem;">Current Period</div>
    <div style="color:#C9A84C;font-size:2.8rem;font-weight:800;line-height:1;letter-spacing:-1px;">{_this_total}</div>
    <div style="color:#8BAFD0;font-size:0.70rem;margin-top:0.4rem;">{_latest_period}</div>
  </div>
  <div style="border-radius:16px;padding:1.5rem 1.6rem;
    background:white;
    box-shadow:0 4px 24px rgba(20,41,90,0.10);
    border-top:3px solid #34d399;">
    <div style="color:#6A82A8;font-size:0.63rem;text-transform:uppercase;letter-spacing:1.8px;font-weight:700;margin-bottom:0.8rem;">Matched</div>
    <div style="color:#34d399;font-size:2.8rem;font-weight:800;line-height:1;letter-spacing:-1px;">{int(_matched)}</div>
    <div style="color:#8BAFD0;font-size:0.70rem;margin-top:0.4rem;">Fully reconciled</div>
  </div>
  <div style="border-radius:16px;padding:1.5rem 1.6rem;
    background:white;
    box-shadow:0 4px 24px rgba(20,41,90,0.10);
    border-top:3px solid {_var_color};">
    <div style="color:#6A82A8;font-size:0.63rem;text-transform:uppercase;letter-spacing:1.8px;font-weight:700;margin-bottom:0.8rem;">Variances</div>
    <div style="color:{_var_color};font-size:2.8rem;font-weight:800;line-height:1;letter-spacing:-1px;">{int(_variances)}</div>
    <div style="color:#8BAFD0;font-size:0.70rem;margin-top:0.4rem;">Require review</div>
  </div>
</div>
""",unsafe_allow_html=True)

    # ── Filters ───────────────────────────────────────────────────────────────
    _fc1,_fc2,_fc3,_fc4=st.columns([1,2,2,0.7])
    with _fc1:
        _sel_period=st.selectbox('Filter by Period',['All Periods']+_periods,key='tracker_period',label_visibility='collapsed')
    _acct_options_tracker=['All Accounts']+sorted(_df['account'].dropna().unique().tolist())
    with _fc2:
        _sel_account=st.selectbox('Filter by Account',_acct_options_tracker,key='tracker_account',label_visibility='collapsed')
    with _fc4:
        if st.button('↺  Refresh', key='tracker_refresh', use_container_width=True):
            _all_hist = _load_tracker()
            _arc_files = list(REPORTS_DIR.glob('*.xlsx'))

            def _arc_dt(p):
                parts = p.stem.split('_')
                try: return datetime.strptime(f"{parts[-2]}_{parts[-1]}", '%Y%m%d_%H%M%S')
                except: return datetime.fromtimestamp(p.stat().st_mtime)

            def _legacy_has_archive(entry):
                try: e_dt = datetime.fromisoformat(entry.get('timestamp',''))
                except: return True   # can't parse → keep
                e_acct = re.sub(r'[^\w]','_', entry.get('account','')).lower()
                for p in _arc_files:
                    a_dt  = _arc_dt(p)
                    a_acct = '_'.join(p.stem.split('_')[1:-2]).lower()
                    names_match = e_acct[:10] in a_acct or a_acct[:10] in e_acct
                    time_close  = abs((a_dt - e_dt).total_seconds()) < 60
                    if names_match and time_close:
                        return True
                return False

            _pruned = []
            for _e in _all_hist:
                _af = _e.get('archive_file','')
                if _af:                                      # new-style entry
                    if (REPORTS_DIR / _af).exists():
                        _pruned.append(_e)
                else:                                        # legacy entry
                    if _legacy_has_archive(_e):
                        _pruned.append(_e)

            if len(_pruned) != len(_all_hist):
                TRACKER_FILE.write_text(
                    json.dumps(_pruned, indent=2, default=str), encoding='utf-8')
            st.rerun()
    _view=_df.copy()
    if _sel_period!='All Periods': _view=_view[_view['period']==_sel_period]
    if _sel_account!='All Accounts': _view=_view[_view['account']==_sel_account]

    # ── History table (custom HTML) ────────────────────────────────────────────
    def _badge(s):
        if s=='MATCH': return '<span style="background:#E4F5EC;color:#0A6B3E;padding:3px 12px;border-radius:20px;font-size:0.68rem;font-weight:700;letter-spacing:0.5px;white-space:nowrap;border:1px solid rgba(52,211,153,0.25);">&#10003; Match</span>'
        return '<span style="background:#FFF4E0;color:#8B5E00;padding:3px 12px;border-radius:20px;font-size:0.68rem;font-weight:700;letter-spacing:0.5px;white-space:nowrap;border:1px solid rgba(248,113,113,0.25);">&#9651; Variance</span>'

    def _fmt(v):
        try: return f'{float(v):,.2f}'
        except: return str(v) if v else '—'

    _rows_html=''
    for _idx,_row in enumerate(_view.to_dict('records')):
        _bg='white' if _idx%2==0 else '#F7FAFF'
        _ts=str(_row.get('timestamp',''))[:16].replace('T',' ')
        _rows_html+=f"""
      <tr style="border-bottom:1px solid #E8EFF8;background:{_bg};transition:background .15s;" onmouseover="this.style.background='#EBF2FF'" onmouseout="this.style.background='{_bg}'">
        <td style="padding:0.85rem 1rem;color:#8BAFD0;font-size:0.76rem;white-space:nowrap;font-family:monospace;">{_ts}</td>
        <td style="padding:0.85rem 1rem;color:#14294A;font-weight:600;font-size:0.82rem;">{_row.get('account','—')}</td>
        <td style="padding:0.85rem 1rem;color:#14294A;font-size:0.82rem;">{_row.get('period','—')}</td>
        <td style="padding:0.85rem 1rem;color:#6A82A8;font-size:0.80rem;">{_row.get('bank_name','—')}</td>
        <td style="padding:0.85rem 1rem;color:#6A82A8;font-size:0.80rem;max-width:160px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;" title="{_row.get('subsidiary','')}">{_row.get('subsidiary','—')}</td>
        <td style="padding:0.85rem 1rem;color:#14294A;font-size:0.80rem;text-align:right;font-variant-numeric:tabular-nums;font-family:monospace;">{_fmt(_row.get('bank_balance'))}</td>
        <td style="padding:0.85rem 1rem;color:#14294A;font-size:0.80rem;text-align:right;font-variant-numeric:tabular-nums;font-family:monospace;">{_fmt(_row.get('gl_balance'))}</td>
        <td style="padding:0.85rem 1rem;">{_badge(_row.get('status',''))}</td>
        <td style="padding:0.85rem 1rem;color:#14294A;font-size:0.80rem;font-weight:600;">{_row.get('preparer','—')}</td>
      </tr>"""

    st.markdown(f"""
<div style="border-radius:16px;overflow:hidden;margin-bottom:1.5rem;
  background:white;
  box-shadow:0 4px 20px rgba(20,41,90,0.10);">
  <div style="overflow-x:auto;">
  <table style="width:100%;border-collapse:collapse;min-width:860px;">
    <thead>
      <tr style="background:#14294A;border-bottom:1px solid rgba(201,168,76,0.15);">
        <th style="padding:0.9rem 1rem;color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;text-align:left;white-space:nowrap;">Date &amp; Time</th>
        <th style="padding:0.9rem 1rem;color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;text-align:left;white-space:nowrap;">Account</th>
        <th style="padding:0.9rem 1rem;color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;text-align:left;white-space:nowrap;">Period</th>
        <th style="padding:0.9rem 1rem;color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;text-align:left;white-space:nowrap;">Bank</th>
        <th style="padding:0.9rem 1rem;color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;text-align:left;white-space:nowrap;">Subsidiary</th>
        <th style="padding:0.9rem 1rem;color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;text-align:right;white-space:nowrap;">Bank Balance</th>
        <th style="padding:0.9rem 1rem;color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;text-align:right;white-space:nowrap;">GL Balance</th>
        <th style="padding:0.9rem 1rem;color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;text-align:left;white-space:nowrap;">Status</th>
        <th style="padding:0.9rem 1rem;color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1.5px;font-weight:700;text-align:left;white-space:nowrap;">Prepared By</th>
      </tr>
    </thead>
    <tbody>{_rows_html}</tbody>
  </table>
  </div>
</div>
""",unsafe_allow_html=True)

    # ── Delete records ────────────────────────────────────────────────────────
    st.markdown("""
<div style="border-radius:14px;overflow:hidden;margin-bottom:1rem;
  background:white;
  box-shadow:0 2px 12px rgba(20,41,90,0.08);border:1px solid #FADBD8;">
  <div style="padding:0.7rem 1.25rem;border-left:3px solid #E74C3C;
    display:flex;align-items:center;gap:0.6rem;">
    <span style="color:#C0392B;font-size:0.8rem;">&#9998;</span>
    <span style="color:#C0392B;font-weight:700;font-size:0.75rem;letter-spacing:1.2px;text-transform:uppercase;">Manage Records</span>
  </div>
  <div style="padding:0.3rem 1.1rem 0.4rem;">
    <p style="color:#6A82A8;font-size:0.76rem;margin:0;">Select entries below to permanently remove them from the tracker.</p>
  </div>
</div>""",unsafe_allow_html=True)

    _entry_labels=[
        f"{str(r.get('timestamp',''))[:16].replace('T',' ')}  ·  {r.get('account','?')}  ·  {r.get('period','?')}"
        for r in _hist]
    _del_col1,_del_col2=st.columns([4,1])
    with _del_col1:
        _to_delete=st.multiselect('Select entries to delete',_entry_labels,
                                   placeholder='Choose entries to remove…',key='del_entries',
                                   label_visibility='collapsed')
    with _del_col2:
        if _to_delete:
            if st.button('🗑  Delete Selected',type='secondary',use_container_width=True):
                _del_set=set(_to_delete)
                _new_hist=[r for i,r in enumerate(_hist) if _entry_labels[i] not in _del_set]
                try:
                    TRACKER_FILE.write_text(json.dumps(_new_hist,indent=2,default=str),encoding='utf-8')
                    st.success(f"Removed {len(_to_delete)} record(s).")
                    st.rerun()
                except Exception as _e:
                    st.error(f"Could not save: {_e}")
        else:
            st.button('🗑  Delete Selected',type='secondary',use_container_width=True,disabled=True)

    st.markdown("<div style='height:0.25rem'></div>",unsafe_allow_html=True)

    # ── By-period summary cards ────────────────────────────────────────────────
    st.markdown('<div style="color:#2a4a6a;font-size:0.72rem;font-weight:700;letter-spacing:2px;text-transform:uppercase;margin-bottom:0.85rem;padding-left:2px;display:flex;align-items:center;gap:0.5rem;"><span style="display:inline-block;width:3px;height:12px;background:linear-gradient(180deg,#C9A84C,#3B82F6);border-radius:2px;"></span>Summary by Period</div>',unsafe_allow_html=True)
    _by_p=(_df.groupby('period')
             .agg(accounts=('account','count'),
                  matched=('status',lambda x:(x=='MATCH').sum()),
                  variances=('status',lambda x:(x=='VARIANCE').sum()),
                  preparers=('preparer',lambda x:', '.join(sorted(set(str(v) for v in x if v))))
             ).reset_index())
    _period_cards=''
    for _,_pr in _by_p.iterrows():
        _all_ok=int(_pr['variances'])==0
        _accent='#34d399' if _all_ok else '#f87171'
        _period_cards+=f"""
  <div style="border-radius:14px;padding:1.2rem 1.5rem;
    background:white;
    box-shadow:0 3px 16px rgba(20,41,90,0.10);
    border-top:2px solid {_accent};">
    <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:0.8rem;">
      <span style="color:#14294A;font-weight:800;font-size:0.88rem;letter-spacing:0.2px;">{_pr['period']}</span>
      {'<span style="background:#E4F5EC;color:#0A6B3E;padding:2px 10px;border-radius:12px;font-size:0.62rem;font-weight:700;letter-spacing:0.8px;border:1px solid rgba(52,211,153,0.25);">ALL CLEAR</span>' if _all_ok else '<span style="background:#FFF4E0;color:#8B5E00;padding:2px 10px;border-radius:12px;font-size:0.62rem;font-weight:700;letter-spacing:0.8px;border:1px solid rgba(248,113,113,0.25);">HAS VARIANCES</span>'}
    </div>
    <div style="display:flex;gap:1.5rem;">
      <div><div style="color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1px;margin-bottom:3px;">Accounts</div><div style="color:#14294A;font-size:1.2rem;font-weight:800;">{int(_pr['accounts'])}</div></div>
      <div><div style="color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1px;margin-bottom:3px;">Matched</div><div style="color:#34d399;font-size:1.2rem;font-weight:800;">{int(_pr['matched'])}</div></div>
      <div><div style="color:#8BAFD0;font-size:0.62rem;text-transform:uppercase;letter-spacing:1px;margin-bottom:3px;">Variances</div><div style="color:{'#f87171' if int(_pr['variances'])>0 else '#6A82A8'};font-size:1.2rem;font-weight:800;">{int(_pr['variances'])}</div></div>
    </div>
    {f'<div style="margin-top:0.7rem;color:#8BAFD0;font-size:0.70rem;letter-spacing:0.2px;">Prepared by: <strong style="color:#14294A;">{_pr["preparers"]}</strong></div>' if _pr["preparers"] else ''}
  </div>"""
    st.markdown(f'<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:0.9rem;">{_period_cards}</div>',unsafe_allow_html=True)
    st.markdown("<div style='height:2rem'></div>",unsafe_allow_html=True)

# ── REPORT ARCHIVE ─────────────────────────────────────────────────────────────
st.markdown("<div style='height:1rem'></div>", unsafe_allow_html=True)
st.markdown("""
<div style="position:relative;border-radius:20px;overflow:hidden;margin-bottom:1.25rem;
  background:linear-gradient(135deg,#0D1F3C 0%,#14294A 60%,#0D2A50 100%);
  box-shadow:0 8px 40px rgba(10,20,50,0.22);">
  <div style="height:3px;background:linear-gradient(90deg,#059669,#34D399,#059669);"></div>
  <div style="padding:1.3rem 1.8rem;display:flex;align-items:center;justify-content:space-between;">
    <div>
      <div style="color:white;font-weight:800;font-size:1.05rem;letter-spacing:0.2px;">
        Report Archive</div>
      <div style="color:#4A72A0;font-size:0.68rem;margin-top:3px;letter-spacing:2px;text-transform:uppercase;">
        Valsoft Corporation &middot; All Generated Reconciliation Files</div>
    </div>
    <div style="background:rgba(52,211,153,0.12);border:1px solid rgba(52,211,153,0.3);
      border-radius:20px;padding:0.3rem 1rem;">
      <span style="color:#34D399;font-size:0.68rem;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;">
        Archive</span>
    </div>
  </div>
</div>
""", unsafe_allow_html=True)

_all_reports = sorted(REPORTS_DIR.glob('*.xlsx'), key=lambda p: p.stat().st_mtime, reverse=True)

if not _all_reports:
    st.markdown("""<div style="background:white;border-radius:16px;padding:2.5rem;text-align:center;
  box-shadow:0 4px 20px rgba(20,41,90,0.08);border:1px solid #E2EAF6;">
  <div style="font-size:2rem;margin-bottom:0.6rem;">📂</div>
  <div style="color:#14294A;font-weight:700;font-size:0.95rem;">No reports archived yet</div>
  <div style="color:#6A82A8;font-size:0.78rem;margin-top:0.3rem;">
    Reports are saved here automatically every time you generate a reconciliation.</div>
</div>""", unsafe_allow_html=True)
else:
    # ── Search / filter bar ────────────────────────────────────────────────────
    _arc_c1, _arc_c2, _arc_c3, _arc_c4 = st.columns([3, 2, 0.9, 0.7])
    _arc_search = _arc_c1.text_input('Search reports', placeholder='Account name or date…',
                                     label_visibility='collapsed', key='arc_search')
    # Collect unique "account" tokens from filenames (Rec_<account>_<timestamp>.xlsx)
    def _parse_report_name(p):
        stem = p.stem  # e.g. Rec_110001___VKMS_JPM_USD_3082_20250715_143022
        parts = stem.split('_')
        # timestamp is last two segments: YYYYMMDD and HHMMSS
        try:
            dt = datetime.strptime(f"{parts[-2]}_{parts[-1]}", '%Y%m%d_%H%M%S')
            acct = ' '.join(parts[1:-2]).replace('_', ' ').strip()
        except Exception:
            dt = datetime.fromtimestamp(p.stat().st_mtime)
            acct = stem.replace('Rec_', '').replace('_', ' ').strip()
        return acct, dt

    _acct_names = sorted(set(_parse_report_name(p)[0] for p in _all_reports))
    _arc_acct_opts = ['All Accounts'] + _acct_names
    _arc_acct = _arc_c2.selectbox('Filter account', _arc_acct_opts,
                                   label_visibility='collapsed', key='arc_acct')
    _arc_c3.markdown(
        f"<div style='color:#6A82A8;font-size:0.78rem;font-weight:600;padding-top:0.6rem;'>"
        f"{len(_all_reports)} report{'s' if len(_all_reports)!=1 else ''}</div>",
        unsafe_allow_html=True)
    if _arc_c4.button('↺  Refresh', key='arc_refresh', use_container_width=True):
        st.rerun()

    # Apply filters
    _filtered = []
    for _p in _all_reports:
        _acct, _dt = _parse_report_name(_p)
        if _arc_acct != 'All Accounts' and _acct != _arc_acct:
            continue
        if _arc_search and _arc_search.lower() not in _acct.lower() \
                and _arc_search.lower() not in _dt.strftime('%Y-%m-%d'):
            continue
        _filtered.append((_p, _acct, _dt))

    if not _filtered:
        st.info("No reports match the current filter.")
    else:
        # ── Column headers ─────────────────────────────────────────────────────
        _hc1, _hc2, _hc3, _hc4, _hc5 = st.columns([3, 2, 1.2, 1.2, 1])
        for _col, _lbl in zip([_hc1, _hc2, _hc3, _hc4, _hc5],
                               ['Account', 'Generated', 'Size', '', '']):
            _col.markdown(
                f"<div style='color:#8BAFD0;font-size:0.67rem;font-weight:700;"
                f"text-transform:uppercase;letter-spacing:1.2px;padding:0.2rem 0.4rem 0.5rem;'>"
                f"{_lbl}</div>", unsafe_allow_html=True)

        st.markdown("<div style='height:0.1rem;background:#E2EAF6;margin-bottom:0.6rem;'></div>",
                    unsafe_allow_html=True)

        # ── Report rows ────────────────────────────────────────────────────────
        for _idx, (_p, _acct, _dt) in enumerate(_filtered):
            _size_kb = round(_p.stat().st_size / 1024, 1)
            _rc1, _rc2, _rc3, _rc4, _rc5 = st.columns([3, 2, 1.2, 1.2, 1])

            _rc1.markdown(
                f"<div style='color:#14294A;font-size:0.82rem;font-weight:600;"
                f"padding:0.55rem 0.4rem;'>📄 {_acct}</div>",
                unsafe_allow_html=True)
            _rc2.markdown(
                f"<div style='color:#6A82A8;font-size:0.78rem;padding:0.55rem 0.4rem;'>"
                f"{_dt.strftime('%b %d, %Y  %H:%M')}</div>",
                unsafe_allow_html=True)
            _rc3.markdown(
                f"<div style='color:#6A82A8;font-size:0.78rem;padding:0.55rem 0.4rem;'>"
                f"{_size_kb} KB</div>",
                unsafe_allow_html=True)

            with _rc4:
                st.download_button(
                    '📥 Download', data=_p.read_bytes(),
                    file_name=_p.name,
                    mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                    key=f'arc_dl_{_idx}', use_container_width=True)

            with _rc5:
                if st.button('🗑', key=f'arc_del_{_idx}', use_container_width=True,
                             help='Delete this report from archive'):
                    try:
                        _p.unlink()
                        st.rerun()
                    except Exception as _e:
                        st.error(f"Could not delete: {_e}")

            if _idx < len(_filtered) - 1:
                st.markdown(
                    "<div style='height:1px;background:#F0F4FB;margin:0 0.4rem;'></div>",
                    unsafe_allow_html=True)

    st.markdown("<div style='height:2rem'></div>", unsafe_allow_html=True)
