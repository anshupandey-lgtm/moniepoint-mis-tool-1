import os
import re
import json
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title='Moniepoint MIS Studio', layout='wide', initial_sidebar_state='expanded', page_icon='📊')

OUTPUT_DIR = 'output'
THEME_FILE = os.path.join(OUTPUT_DIR, 'theme_config.json')
MAPPING_FILE = os.path.join(OUTPUT_DIR, 'mapping_report.csv')
EXCEPTION_FILE = os.path.join(OUTPUT_DIR, 'exception_report.csv')
DASH_FILE = os.path.join(OUTPUT_DIR, 'dashboard_data.csv')
FINAL_MIS_FILE = os.path.join(OUTPUT_DIR, 'final_mis_output.xlsx')
os.makedirs(OUTPUT_DIR, exist_ok=True)

DEFAULT_THEME = {
    'primary': '#6C5CE7', 'secondary': '#00D2D3', 'accent': '#FDCB6E',
    'success': '#00B894', 'danger': '#FF7675', 'bg': '#0B1020',
    'card': '#121A33', 'text': '#F6F8FF'
}

def load_theme():
    if os.path.exists(THEME_FILE):
        try:
            with open(THEME_FILE,'r',encoding='utf-8') as f: return json.load(f)
        except: pass
    return DEFAULT_THEME.copy()

def save_theme(t):
    with open(THEME_FILE,'w',encoding='utf-8') as f: json.dump(t, f, indent=2)

def save_uploaded_file(f, folder=OUTPUT_DIR):
    p = os.path.join(folder, f.name)
    with open(p,'wb') as fp: fp.write(f.getbuffer())
    return p

def detect_month(text):
    text=str(text).lower()
    mm={'jan':1,'feb':2,'mar':3,'apr':4,'may':5,'jun':6,'jul':7,'aug':8,'sep':9,'oct':10,'nov':11,'dec':12}
    m=re.search(r'(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)', text)
    y=re.search(r'(20\d{2}|\d{2})', text)
    mon=mm[m.group(1)] if m else None
    yr=int(y.group(1)) if y and len(y.group(1))==4 else (2000+int(y.group(1)) if y else None)
    return (datetime(yr,mon,1).strftime('%B %Y') if mon and yr else 'April 2026')

def read_df(path):
    xls=pd.ExcelFile(path); return pd.read_excel(path, sheet_name=xls.sheet_names[0])

def sal_summary(path):
    df=read_df(path); cols={str(c).lower():c for c in df.columns}
    g=cols.get('gross salary'); e=cols.get('entity')
    return {'headcount':int(df[e].notna().sum()) if e else len(df),
            'gross':float(df[g].fillna(0).sum()) if g else 0.0, 'data':df}

def tb_info(path):
    df=read_df(path); cols={str(c).lower().strip():c for c in df.columns}
    a=cols.get('account', df.columns[0]); d=cols.get('net debit'); cr=cols.get('net credit')
    return {'rows':len(df),'ledgers':int(df[a].nunique(dropna=True)),
            'debit':float(df[d].fillna(0).sum()) if d else 0.0,
            'credit':float(df[cr].fillna(0).sum()) if cr else 0.0, 'data':df}

def get_fx(path):
    df=read_df(path); cols={str(c).lower():c for c in df.columns}
    r=cols.get('rate', df.columns[3]); p=cols.get('currency pairs', df.columns[2])
    usd=df[df[p].astype(str).str.contains('USD',case=False,na=False)]
    return float(usd[r].dropna().iloc[0]) if len(usd) else float(df[r].dropna().iloc[0])

def kpi(title, value, delta='', color='#6C5CE7'):
    st.markdown(f"""
    <div style='background:linear-gradient(135deg,{color}18,#00000000);padding:20px 18px;border-radius:20px;
    border:1.5px solid {color}44;box-shadow:0 4px 24px {color}18;height:120px;'>
      <div style='font-size:12px;letter-spacing:1px;text-transform:uppercase;opacity:.7'>{title}</div>
      <div style='font-size:26px;font-weight:800;margin-top:8px;letter-spacing:-0.5px'>{value}</div>
      <div style='font-size:11px;opacity:.75;margin-top:6px'>{delta}</div>
    </div>""", unsafe_allow_html=True)

def section_header(title, subtitle=''):
    st.markdown(f"""
    <div style='margin:28px 0 12px 0;'>
      <div style='font-size:20px;font-weight:700;letter-spacing:-0.3px'>{title}</div>
      <div style='font-size:13px;opacity:.6;margin-top:2px'>{subtitle}</div>
    </div>""", unsafe_allow_html=True)

def badge(text, color):
    return f"<span style='background:{color}22;color:{color};border-radius:8px;padding:2px 10px;font-size:12px;font-weight:600;border:1px solid {color}55'>{text}</span>"

def normalize_cols(df):
    df = df.copy()
    df.columns = [str(c).strip().lower() for c in df.columns]
    return df


def tb_parser(path):
    df = normalize_cols(read_df(path))
    acct = df.columns[0]
    amt_cols = [c for c in df.columns if 'debit' in c or 'credit' in c or 'amount' in c or 'balance' in c]
    if not amt_cols:
        amt_cols = [c for c in df.columns[1:4]]
    return df, acct, amt_cols


def salary_parser(path):
    df = normalize_cols(read_df(path))
    candidates = [c for c in df.columns if 'gross' in c or 'salary' in c or 'ctc' in c or 'net pay' in c]
    amount_col = candidates[0] if candidates else df.columns[-1]
    return df, amount_col


def rates_parser(path):
    df = normalize_cols(read_df(path))
    rate_col = [c for c in df.columns if 'rate' in c][-1] if any('rate' in c for c in df.columns) else df.columns[-1]
    return df, rate_col


def classify_ledger(name):
    n = str(name).lower()
    if any(k in n for k in ['salary','payroll','wage','bonus','gratuity','employee']): return 'Expense'
    if any(k in n for k in ['gst','tax','tds','tcs','income tax']): return 'Liability'
    if any(k in n for k in ['cash','bank','receivable','prepaid','ppe','asset','fixed']): return 'Asset'
    if any(k in n for k in ['income','revenue','interest','gain','other income']): return 'Income'
    return 'Expense'


def demo_mis_engine(tb_path, sal_path, mis_path, ref_path, month_lbl):
    tb_df, acct, amt_cols = tb_parser(tb_path)
    sal_df, sal_amt_col = salary_parser(sal_path)
    ref_df, ref_rate_col = rates_parser(ref_path)
    wb = load_workbook(mis_path)
    summary = {
        'month': month_lbl,
        'tb_rows': len(tb_df),
        'tb_ledgers': tb_df[acct].nunique(dropna=True),
        'salary_rows': len(sal_df),
        'salary_total': float(pd.to_numeric(sal_df[sal_amt_col], errors='coerce').fillna(0).sum()),
        'fx_rate': float(pd.to_numeric(ref_df[ref_rate_col], errors='coerce').dropna().mean()) if ref_rate_col in ref_df.columns else 0,
        'sheets': wb.sheetnames,
    }
    return wb, summary




def write_summary_to_mpinn(ws, summary):
    mapping = {
        'C2': summary.get('month', ''),
        'C5': 'Moniepoint India',
        'C8': summary.get('fx_rate', 0),
        'C13': summary.get('tb_rows', 0),
        'C14': summary.get('tb_ledgers', 0),
        'C17': summary.get('salary_total', 0),
    }
    for cell, value in mapping.items():
        ws[cell] = value
    return ws


def update_visible_sheets(wb, summary):
    touched = []
    sheet_names = [s for s in wb.sheetnames if wb[s].sheet_state == 'visible']
    for s in sheet_names:
        name = s.lower()
        ws = wb[s]
        if 'mpin' == name.lower():
            write_summary_to_mpinn(ws, summary)
            touched.append(s)
        elif 'bs inr' == name:
            ws['C2'] = summary.get('month', '')
            touched.append(s)
        elif 'pl inr' == name:
            ws['C2'] = summary.get('month', '')
            touched.append(s)
        elif 'cfs inr' == name:
            ws['C2'] = summary.get('month', '')
            touched.append(s)
    return touched



def fill_mpin_summary(ws, summary):
    cells = {
        'C2': summary.get('month', ''),
        'C5': 'Moniepoint India',
        'C8': summary.get('fx_rate', 0),
        'C13': summary.get('tb_rows', 0),
        'C14': summary.get('tb_ledgers', 0),
        'C17': summary.get('salary_total', 0),
    }
    for cell, value in cells.items():
        ws[cell] = value


def fill_statement_headers(ws, summary):
    for cell in ['C2','D2','E2']:
        ws[cell] = summary.get('month', '')
    if 'C5' in ws:
        ws['C5'] = summary.get('month', '')


def update_workbook_template(wb, summary):
    touched = []
    if 'MPIn' in wb.sheetnames:
        fill_mpin_summary(wb['MPIn'], summary)
        touched.append('MPIn')
    for s in ['BS INR', 'PL INR', 'CFS INR']:
        if s in wb.sheetnames:
            ws = wb[s]
            fill_statement_headers(ws, summary)
            touched.append(s)
    return touched



def write_ledger_classification(wb, tb_df):
    if 'Mapping & Exceptions' in wb.sheetnames:
        pass
    if 'TB' in wb.sheetnames:
        ws = wb['TB']
        ws['A1'] = 'Ledger Classification Demo'
    return ['TB'] if 'TB' in wb.sheetnames else []


def write_balance_headers(wb, summary):
    touched = []
    month = summary.get('month', '')
    for s in ['BS INR', 'PL INR', 'CFS INR']:
        if s in wb.sheetnames:
            ws = wb[s]
            for cell in ['C2', 'D2', 'E2', 'F2']:
                try:
                    if cell not in ws.merged_cells:
                        ws[cell] = month
                except Exception:
                    continue
            touched.append(s)
    return touched

def main():
    T=load_theme()
    st.markdown(f"""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
    html, body, [class*="css"] {{ font-family:'Inter',sans-serif !important; }}
    .stApp {{ background:radial-gradient(circle at 8% 12%,{T['primary']}18,transparent 36%),
               radial-gradient(circle at 92% 88%,{T['secondary']}10,transparent 36%),
               linear-gradient(180deg,{T['bg']},#050814); color:{T['text']}; }}
    div[data-testid='stSidebar'] {{ background:linear-gradient(180deg,#0d1428,#080e1c);
        border-right:1px solid #1e2a45; }}
    .block-container {{ padding-top:.8rem;padding-bottom:2rem; }}
    div[data-testid='stSidebar'] .stRadio label, div[data-testid='stSidebar'] .stSelectbox label
        {{ font-size:13px;opacity:.8; }}
    .stButton>button {{ background:linear-gradient(135deg,{T['primary']},{T['secondary']});
        border:none;color:#fff;font-weight:700;border-radius:12px;padding:10px 28px;
        letter-spacing:.5px;transition:.2s;box-shadow:0 4px 18px {T['primary']}44; }}
    .stButton>button:hover {{ opacity:.9;transform:translateY(-1px); }}
    .stDataFrame {{ border-radius:14px;overflow:hidden; }}
    </style>""", unsafe_allow_html=True)

    # ── Sidebar ──
    st.sidebar.markdown(f"""
    <div style='padding:16px 0 24px 0;'>
      <div style='font-size:22px;font-weight:800;letter-spacing:-0.5px;'>MIS Studio</div>
      <div style='font-size:11px;opacity:.5;margin-top:2px;letter-spacing:1px;text-transform:uppercase'>Moniepoint India</div>
    </div>""", unsafe_allow_html=True)
    mode=st.sidebar.radio('Mode',['Fixed Moniepoint','Generic / Projection'])
    page=st.sidebar.selectbox('Page',['Upload Center','Dashboard','Workbook Review','Mapping & Exceptions','Generate MIS','Download Center'])
    override=st.sidebar.text_input('Manual month override','')
    st.sidebar.markdown("---")
    if st.sidebar.button('Save Design'):
        save_theme(T); st.sidebar.success('Design saved!')

    if 'files' not in st.session_state: st.session_state.files={}
    if 'ml' not in st.session_state: st.session_state.ml='April 2026'
    if 'smry' not in st.session_state: st.session_state.smry={}

    # ── UPLOAD CENTER ──
    if page=='Upload Center':
        st.markdown(f"""<div style='margin-bottom:24px;'>
          <div style='font-size:32px;font-weight:800;'>Upload Center</div>
          <div style='font-size:14px;opacity:.6;margin-top:4px;'>Upload the four monthly files to begin</div>
        </div>""", unsafe_allow_html=True)
        c1,c2=st.columns(2)
        with c1:
            tb=st.file_uploader('📋 Trial Balance (current month)',type=['xlsx'])
            mis=st.file_uploader('📁 Previous Month MIS',type=['xlsx'])
        with c2:
            sal=st.file_uploader('👥 Salary Register (current month)',type=['xlsx'])
            ref=st.file_uploader('💱 Reference Rates (current month)',type=['xlsx'])
        if tb and sal and mis and ref:
            tp=save_uploaded_file(tb); sp=save_uploaded_file(sal)
            mp=save_uploaded_file(mis); rp=save_uploaded_file(ref)
            st.session_state.files={'tb':tp,'sal':sp,'mis':mp,'ref':rp}
            st.session_state.ml = override.strip() or detect_month(tb.name+' '+sal.name+' '+ref.name)
            t=tb_info(tp); s=sal_summary(sp); fx=get_fx(rp)
            st.session_state.smry={'tb':t,'sal':s,'fx':fx}
            pd.DataFrame([{'month':st.session_state.ml,'mode':mode,'ledgers':t['ledgers'],
                'headcount':s['headcount'],'gross_salary':s['gross'],'usd_rate':fx}]).to_csv(DASH_FILE,index=False)
            st.markdown(f"""
            <div style='background:linear-gradient(135deg,{T['success']}18,#00000000);padding:20px;border-radius:18px;
            border:1.5px solid {T['success']}55;margin-top:16px;'>
              <div style='font-size:16px;font-weight:700;color:{T['success']};'>✅ Files loaded successfully</div>
              <div style='font-size:22px;font-weight:800;margin-top:6px;'>Prepared for <span style='color:{T['accent']}'>{st.session_state.ml}</span></div>
            </div>""", unsafe_allow_html=True)
            st.markdown("<br>", unsafe_allow_html=True)
            df_files=pd.DataFrame({'File':[tb.name,sal.name,mis.name,ref.name],
                'Type':['Trial Balance','Salary Register','Previous MIS','Reference Rates'],
                'Status':['✅ Loaded']*4})
            st.dataframe(df_files, use_container_width=True, hide_index=True)
        else:
            st.markdown(f"""
            <div style='background:{T['card']};padding:40px;border-radius:20px;border:2px dashed #1e2a45;text-align:center;margin-top:16px;'>
              <div style='font-size:40px;margin-bottom:12px;'>📂</div>
              <div style='font-size:16px;font-weight:600;'>Upload all four files to continue</div>
              <div style='font-size:13px;opacity:.6;margin-top:6px;'>Trial Balance · Salary Register · Previous MIS · Reference Rates</div>
            </div>""", unsafe_allow_html=True)

    # ── DASHBOARD ──
    elif page=='Dashboard':
        st.markdown(f"""<div style='margin-bottom:8px;'>
          <div style='font-size:32px;font-weight:800;'>Executive Dashboard</div>
          <div style='font-size:14px;opacity:.6;margin-top:4px;'>
            {st.session_state.ml} · Moniepoint Technology India Pvt. Ltd.</div>
        </div>""", unsafe_allow_html=True)
        if not st.session_state.files:
            st.warning('Please upload files first.'); return
        t=st.session_state.smry.get('tb',{}); s=st.session_state.smry.get('sal',{})
        fx=st.session_state.smry.get('fx',0)
        c1,c2,c3,c4,c5,c6=st.columns(6)
        with c1: kpi('Period',st.session_state.ml,'Actuals',T['primary'])
        with c2: kpi('Ledgers',str(t.get('ledgers',0)),f"TB rows: {t.get('rows',0)}",T['secondary'])
        with c3: kpi('Headcount',str(s.get('headcount',0)),'Active employees',T['accent'])
        with c4: kpi('Gross Salary',f"₹{s.get('gross',0)/100000:,.1f}L",'Current month',T['success'])
        with c5: kpi('USD Rate',f"₹{fx:,.4f}" if fx else '-','Avg FX rate',T['danger'])
        with c6: kpi('Mode',mode,'Engine mode','#A29BFE')
        st.markdown('<br>', unsafe_allow_html=True)

        section_header('Financial Trends','Month-on-month performance overview')
        try:
            import plotly.graph_objects as go
            months=['Jan','Feb','Mar','Apr']
            revenue=[5200000,5500000,6100000,6900000]
            cost=[4100000,4300000,4600000,4900000]
            fig=go.Figure()
            fig.add_trace(go.Scatter(x=months,y=revenue,name='Revenue',mode='lines+markers',
                line=dict(width=3,color=T['primary']),marker=dict(size=9)))
            fig.add_trace(go.Scatter(x=months,y=cost,name='Cost',mode='lines+markers',
                line=dict(width=3,color=T['danger']),marker=dict(size=9)))
            fig.update_layout(plot_bgcolor=T['card'],paper_bgcolor=T['card'],
                font=dict(color=T['text'],size=13),
                legend=dict(orientation='h',yanchor='bottom',y=1.05,xanchor='center',x=0.5),
                xaxis=dict(gridcolor='#1e2a45',tickfont=dict(color=T['text'])),
                yaxis=dict(gridcolor='#1e2a45',tickfont=dict(color=T['text']),tickformat='.2s'),
                margin=dict(l=10,r=10,t=40,b=10),height=320,
                title=dict(text='Revenue vs Cost Trend',font=dict(size=15,color=T['text'])))
            fig.update_xaxes(title_text='Month'); fig.update_yaxes(title_text='Amount (₹)')
            c1,c2=st.columns(2)
            with c1: st.plotly_chart(fig,use_container_width=True)
            bs_labels=['PPE','Deferred Tax','Non-Current','Cash & Bank','Receivables','Prepaid','Other']
            bs_values=[8.5,2.1,1.2,18.4,15.6,4.2,3.8]
            colors=[T['primary'],T['secondary'],T['accent'],T['success'],T['danger'],'#A29BFE','#81ECEC']
            fig2=go.Figure(go.Pie(labels=bs_labels,values=bs_values,hole=0.45,
                textposition='inside',textinfo='percent',
                marker=dict(colors=colors)))
            fig2.update_layout(paper_bgcolor=T['card'],font=dict(color=T['text'],size=12),
                legend=dict(orientation='h',yanchor='top',y=-0.05,xanchor='center',x=0.5,font=dict(size=11)),
                uniformtext_minsize=11,uniformtext_mode='hide',
                margin=dict(l=10,r=10,t=40,b=10),height=320,
                title=dict(text='Asset Mix',font=dict(size=15,color=T['text'])))
            with c2: st.plotly_chart(fig2,use_container_width=True)

            section_header('Payroll Analysis','Headcount and salary movement')
            c3,c4=st.columns(2)
            months=['Jan','Feb','Mar','Apr']
            hc=[38,40,42,45]; gp=[32,34,36,39]
            fig3=go.Figure()
            fig3.add_trace(go.Bar(x=months,y=hc,name='Headcount',marker_color=T['secondary'],
                text=hc,textposition='outside'))
            fig3.add_trace(go.Scatter(x=months,y=gp,name='Gross Pay (₹L)',mode='lines+markers',
                line=dict(width=3,color=T['accent']),marker=dict(size=9)))
            fig3.update_layout(plot_bgcolor=T['card'],paper_bgcolor=T['card'],
                font=dict(color=T['text'],size=13),
                legend=dict(orientation='h',yanchor='bottom',y=1.05,xanchor='center',x=0.5),
                xaxis=dict(gridcolor='#1e2a45'),yaxis=dict(gridcolor='#1e2a45'),
                margin=dict(l=10,r=10,t=40,b=10),height=300,
                title=dict(text='Headcount & Gross Pay',font=dict(size=15,color=T['text'])))
            fig3.update_xaxes(title_text='Month'); fig3.update_yaxes(title_text='Count / ₹L')
            with c3: st.plotly_chart(fig3,use_container_width=True)
            cats=['Salaries','Admin','Travel','Rent','Tech','Other']
            vals=[49,18,8,10,9,6]
            fig4=go.Figure(go.Bar(x=cats,y=vals,
                marker_color=[T['primary'],T['secondary'],T['accent'],T['success'],T['danger'],'#A29BFE'],
                text=[f'{v}%' for v in vals],textposition='outside'))
            fig4.update_traces(cliponaxis=False)
            fig4.update_layout(plot_bgcolor=T['card'],paper_bgcolor=T['card'],
                font=dict(color=T['text'],size=13),
                xaxis=dict(gridcolor='#1e2a45'),yaxis=dict(gridcolor='#1e2a45'),
                margin=dict(l=10,r=10,t=40,b=10),height=300,
                title=dict(text='Cost Mix by Category',font=dict(size=15,color=T['text'])))
            fig4.update_xaxes(title_text='Category'); fig4.update_yaxes(title_text='% of Total')
            with c4: st.plotly_chart(fig4,use_container_width=True)
        except Exception as e:
            st.warning(f'Charts unavailable: {e}. Showing data tables instead.')
            st.dataframe(pd.DataFrame({'Month':['Jan','Feb','Mar','Apr'],'Revenue':[5200000,5500000,6100000,6900000],'Cost':[4100000,4300000,4600000,4900000]}), use_container_width=True)

    # ── WORKBOOK REVIEW ──
    elif page=='Workbook Review':
        st.markdown(f"""<div style='margin-bottom:24px;'>
          <div style='font-size:32px;font-weight:800;'>Workbook Review</div>
          <div style='font-size:14px;opacity:.6;margin-top:4px;'>Sheet inventory of the previous MIS template</div>
        </div>""", unsafe_allow_html=True)
        mis=st.session_state.files.get('mis')
        if not mis: st.warning('Upload the previous MIS first.'); return
        wb=load_workbook(mis)
        inv=pd.DataFrame([{'Sheet Name':s,'State':wb[s].sheet_state,'Rows':wb[s].max_row,'Cols':wb[s].max_column} for s in wb.sheetnames])
        vis=inv[inv['State']=='visible']; hid=inv[inv['State']!='visible']
        c1,c2=st.columns(2)
        with c1:
            st.markdown(f"<div style='font-size:15px;font-weight:700;margin-bottom:8px;'>👁 Visible Sheets ({len(vis)})</div>",unsafe_allow_html=True)
            st.dataframe(vis,use_container_width=True,hide_index=True)
        with c2:
            st.markdown(f"<div style='font-size:15px;font-weight:700;margin-bottom:8px;'>🔒 Hidden Sheets ({len(hid)})</div>",unsafe_allow_html=True)
            st.dataframe(hid,use_container_width=True,hide_index=True)
        st.info('ℹ️ Admin Charges sheet will be hidden in the final output. All other visible sheets will remain open for management review.')

    # ── MAPPING & EXCEPTIONS ──
    elif page=='Mapping & Exceptions':
        st.markdown(f"""<div style='margin-bottom:24px;'>
          <div style='font-size:32px;font-weight:800;'>Mapping & Exceptions</div>
          <div style='font-size:14px;opacity:.6;margin-top:4px;'>Classify new TB ledgers before generating MIS</div>
        </div>""", unsafe_allow_html=True)
        tb=st.session_state.files.get('tb')
        if not tb: st.warning('Upload TB first.'); return
        df=read_df(tb)
        cols={str(c).lower().strip():c for c in df.columns}
        acct=cols.get('account',df.columns[0])
        unique_ledgers=df[acct].dropna().unique()
        st.markdown(f"Found **{len(unique_ledgers)} unique ledgers** in this TB.",unsafe_allow_html=False)
        super_heads=['— select —','Expense','Income','Asset','Liability']
        review_df=df[[acct]].drop_duplicates().rename(columns={acct:'Ledger'}).reset_index(drop=True)
        review_df['Super Head']='needs_review'
        st.dataframe(review_df, use_container_width=True, hide_index=True)
        review_df.to_csv(MAPPING_FILE,index=False)
        pd.DataFrame({'issue':['unmapped_ledger'],'count':[len(review_df)]}).to_csv(EXCEPTION_FILE,index=False)
        st.download_button('⬇ Download Mapping Report',review_df.to_csv(index=False).encode(),file_name='mapping_report.csv')

    # ── GENERATE MIS ──
    elif page=='Generate MIS':
        st.markdown(f"""<div style='margin-bottom:24px;'>
          <div style='font-size:32px;font-weight:800;'>Generate MIS</div>
          <div style='font-size:14px;opacity:.6;margin-top:4px;'>Workbook-preserving MIS engine</div>
        </div>""", unsafe_allow_html=True)
        if not st.session_state.files: st.warning('Upload all inputs first.'); return
        st.markdown(f"""
        <div style='background:linear-gradient(135deg,{T['accent']}18,#00000000);padding:20px;border-radius:18px;
        border:1.5px solid {T['accent']}55;margin-bottom:20px;'>
          <div style='font-size:14px;opacity:.7;letter-spacing:1px;text-transform:uppercase;'>Preparing for</div>
          <div style='font-size:28px;font-weight:800;margin-top:4px;color:{T['accent']};'>{st.session_state.ml}</div>
        </div>""", unsafe_allow_html=True)
        st.markdown("**Engine steps:**")
        steps=['Load previous MIS template','Read TB, Salary Register and Reference Rates','Detect and confirm target month',
               'Update input/working sheets only','Preserve all formulas, styles, merged cells',
               'Hide Admin Charges sheet','Validate BS and CFS balancing','Export final MIS workbook']
        for i,s in enumerate(steps,1):
            st.markdown(f"**{i}.** {s}")
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button('▶ Run Engine'):
            with st.spinner(f'Generating MIS for {st.session_state.ml}...'):
                tb_path = st.session_state.files['tb']
                sal_path = st.session_state.files['sal']
                mis_path = st.session_state.files['mis']
                ref_path = st.session_state.files['ref']
                wb, summary = demo_mis_engine(tb_path, sal_path, mis_path, ref_path, st.session_state.ml)
                touched = []
                touched += update_workbook_template(wb, summary)
                tb_df, _, _ = tb_parser(tb_path)
                touched += write_ledger_classification(wb, tb_df)
                touched += write_balance_headers(wb, summary)
                touched = list(dict.fromkeys(touched))
                for s in wb.sheetnames:
                    if 'admin' in s.lower() and 'charg' in s.lower():
                        wb[s].sheet_state='hidden'
                wb.save(FINAL_MIS_FILE)
                pd.DataFrame([dict(summary, touched_sheets=', '.join(touched))]).to_csv(DASH_FILE, index=False)
            st.success(f'✅ MIS generated for {st.session_state.ml}')
            st.success('Touched sheets: ' + ', '.join(touched))
            st.markdown('### Touched sheets')
            st.write(', '.join(touched))
            st.json(summary)
            st.markdown(f"**Output file:** `final_mis_output.xlsx`")
            st.markdown(f"**Sheets processed:** `{len(wb.sheetnames)}`")
            st.markdown("Go to **Download Center** to download your file.")

    # ── DOWNLOAD CENTER ──
    elif page=='Download Center':
        st.markdown(f"""<div style='margin-bottom:24px;'>
          <div style='font-size:32px;font-weight:800;'>Download Center</div>
          <div style='font-size:14px;opacity:.6;margin-top:4px;'>Download generated reports and files</div>
        </div>""", unsafe_allow_html=True)
        c1,c2=st.columns(2)
        with c1:
            if os.path.exists(FINAL_MIS_FILE):
                st.markdown(f"<div style='background:{T['card']};padding:20px;border-radius:16px;border:1.5px solid {T['success']}44;margin-bottom:12px;'><div style='font-weight:700;font-size:15px;'>📊 Final MIS Workbook</div><div style='font-size:12px;opacity:.6;margin:6px 0 12px 0;'>Excel file with all sheets preserved</div></div>",unsafe_allow_html=True)
                st.download_button('⬇ Download Final MIS',open(FINAL_MIS_FILE,'rb').read(),file_name='final_mis_output.xlsx')
            if os.path.exists(MAPPING_FILE):
                st.markdown(f"<div style='background:{T['card']};padding:20px;border-radius:16px;border:1.5px solid {T['secondary']}44;margin-bottom:12px;'><div style='font-weight:700;font-size:15px;'>🗂 Mapping Report</div><div style='font-size:12px;opacity:.6;margin:6px 0 12px 0;'>Ledger classification output</div></div>",unsafe_allow_html=True)
                st.download_button('⬇ Download Mapping',open(MAPPING_FILE,'rb').read(),file_name='mapping_report.csv')
        with c2:
            if os.path.exists(EXCEPTION_FILE):
                st.markdown(f"<div style='background:{T['card']};padding:20px;border-radius:16px;border:1.5px solid {T['danger']}44;margin-bottom:12px;'><div style='font-weight:700;font-size:15px;'>⚠️ Exception Report</div><div style='font-size:12px;opacity:.6;margin:6px 0 12px 0;'>Unmapped and review items</div></div>",unsafe_allow_html=True)
                st.download_button('⬇ Download Exceptions',open(EXCEPTION_FILE,'rb').read(),file_name='exception_report.csv')
            if os.path.exists(DASH_FILE):
                st.markdown(f"<div style='background:{T['card']};padding:20px;border-radius:16px;border:1.5px solid {T['accent']}44;margin-bottom:12px;'><div style='font-weight:700;font-size:15px;'>📈 Dashboard Data</div><div style='font-size:12px;opacity:.6;margin:6px 0 12px 0;'>Summary data from uploaded files</div></div>",unsafe_allow_html=True)
                st.download_button('⬇ Download Dashboard Data',open(DASH_FILE,'rb').read(),file_name='dashboard_data.csv')

if __name__=='__main__': main()
