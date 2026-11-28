"""Optional local CommandSheet server. Run: python analyst_server.py
Requires pandas, openpyxl, xlrd. Optional OPENAI_API_KEY enables schema-only AI intent parsing.
Listens only on localhost; uploaded data is handled in memory and never stored by this server.
"""
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from pathlib import Path
from io import BytesIO
import json, os, re, statistics, math, urllib.request
import pandas as pd
ROOT=Path(__file__).resolve().parent
WEB=ROOT/'dist' if (ROOT/'dist'/'analyst.html').exists() else ROOT
MAX_BYTES=25*1024*1024
def serial(v):
    if pd.isna(v): return None
    if hasattr(v,'isoformat'): return v.isoformat()
    if hasattr(v,'item'): return v.item()
    return v
def number(v):
    if isinstance(v,(int,float)) and not isinstance(v,bool) and math.isfinite(v):return float(v)
    if not isinstance(v,str):return None
    x=v.strip()
    neg=x.startswith('(') and x.endswith(')')
    if neg:x=x[1:-1].strip()
    x=re.sub(r'^(?:TZS|TSh|USD|EUR|GBP|[$€£])\s*|\s*(?:TZS|TSh|USD|EUR|GBP)$','',x,flags=re.I).strip()
    if not re.fullmatch(r'-?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?',x) or re.match(r'^-?0\d',x):return None
    n=float(x.replace(',',''));return -abs(n) if neg else n
def frame(data):
    headers=data.get('headers',[]);rows=data.get('rows',[])
    if not isinstance(headers,list) or not isinstance(rows,list) or len(headers)>250 or len(rows)>50000:raise ValueError('Dataset limits exceeded')
    return pd.DataFrame(rows,columns=range(len(headers))),headers
def propose(data):
    df,headers=frame(data)
    # Proposal only. Never edits or deletes the source. Formula cells excluded by caller.
    result=[]
    duplicates=df.duplicated(keep='first')
    for i in df.index[duplicates]:
        if any(str(v).strip() for v in df.iloc[i].tolist() if not pd.isna(v)):result.append({'row':int(i),'col':-1,'type':'Duplicate row'})
    for j in df.columns:
        s=df[j]
        for i,v in s.items():
            if isinstance(v,str) and v.strip()!=v:result.append({'row':int(i),'col':int(j),'type':'Trim whitespace','after':v.strip()})
    return {'proposals':result,'rows':len(df),'columns':len(headers)}
def query(data,intent):
    df,headers=frame(data)
    op=intent.get('op'); c=intent.get('column'); group=intent.get('group')
    if op=='count_rows':return {'text':f'{len(df)} records.'}
    if not isinstance(c,int) or not 0<=c<len(headers):raise ValueError('Select a valid column')
    if op=='count':return {'text':f'Nonempty {headers[c]}: {sum(not pd.isna(v) and str(v).strip()!="" for v in df[c])}'}
    if re.search(r'\b(id|code|phone|account|reference|tin|vrn)\b',str(headers[c]),re.I):raise ValueError('Identifier aggregation is not appropriate')
    currencies=set()
    for v in df[c]:
        if isinstance(v,str):
            m=re.search(r'\b(TZS|TSh|USD|EUR|GBP)\b|[$€£]',v,re.I)
            if m:currencies.add(m.group().upper().replace('TSH','TZS').replace('$','USD').replace('€','EUR').replace('£','GBP'))
    if len(currencies)>1:raise ValueError('Mixed currency column; no conversion performed')
    vals=pd.to_numeric(df[c].map(number),errors='coerce')
    funcs={'sum':'sum','average':'mean','median':'median','min':'min','max':'max'}
    if op not in funcs:raise ValueError('Unsupported operation')
    if vals.dropna().empty:raise ValueError('No numeric observations')
    if group is not None:
        if not isinstance(group,int) or not 0<=group<len(headers):raise ValueError('Invalid group column')
        g=pd.DataFrame({'key':df[group].astype(str),'value':vals}).dropna(subset=['value']).groupby('key')['value'].agg(funcs[op]).sort_values(ascending=False)
        result=[[str(k),float(v)] for k,v in g.items()]
        return {'text':'\n'.join(f'{k}: {v:,.4g}' for k,v in result[:20]),'chart':result[:100]}
    value=getattr(vals.dropna(),funcs[op])()
    return {'text':f'{op} of {headers[c]}: {value:,.6g} ({vals.count()} numeric observations).'}
def ai_complete(system,user):
    key=os.environ.get('OPENAI_API_KEY')
    if not key:raise ValueError('AI is not configured; use the local question grammar.')
    # Only the user question and header labels are sent; rows are not transmitted.
    req=urllib.request.Request('https://api.openai.com/v1/chat/completions',data=json.dumps({'model':os.environ.get('OPENAI_MODEL','gpt-4o-mini'),'messages':[{'role':'system','content':system},{'role':'user','content':json.dumps(user)}],'response_format':{'type':'json_object'},'temperature':0}).encode(),headers={'Authorization':'Bearer '+key,'Content-Type':'application/json'})
    with urllib.request.urlopen(req,timeout=25) as response: result=json.load(response)
    return json.loads(result['choices'][0]['message']['content'])
def ai_intent(question,headers):
    return ai_complete('Translate a spreadsheet question into JSON. Return only {op,column,group}. Allowed op: count_rows,count,sum,average,median,min,max. column and group are zero-based header indexes; group null unless requested. If unsupported, op must be unsupported. Do not generate code or invent data.',{'question':question,'headers':headers})
class Handler(SimpleHTTPRequestHandler):
    def __init__(self,*a,**kw):super().__init__(*a,directory=str(WEB),**kw)
    def json_reply(self,obj,status=200):
        b=json.dumps(obj,default=serial,allow_nan=False).encode();self.send_response(status);self.send_header('Content-Type','application/json');self.send_header('Content-Length',str(len(b)));self.end_headers();self.wfile.write(b)
    def do_GET(self):
        if self.path=='/api/health':return self.json_reply({'python':True,'ai':bool(os.environ.get('OPENAI_API_KEY'))})
        if self.path.startswith('/api/'):return self.json_reply({'error':'Not found'},404)
        super().do_GET()
    def do_POST(self):
        try:
            length=int(self.headers.get('Content-Length','0'))
            if length<=0 or length>MAX_BYTES:raise ValueError('Request size limit exceeded')
            content=self.rfile.read(length)
            if self.path=='/api/convert-xls':
                sheets=pd.read_excel(BytesIO(content),sheet_name=None,header=None,engine='xlrd',dtype=object)
                out=BytesIO()
                with pd.ExcelWriter(out,engine='openpyxl') as writer:
                    for name,df in sheets.items():df.to_excel(writer,sheet_name=name[:31],index=False,header=False)
                b=out.getvalue();self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Length',str(len(b)));self.end_headers();self.wfile.write(b);return
            data=json.loads(content)
            if self.path=='/api/propose':return self.json_reply(propose(data))
            if self.path=='/api/query':return self.json_reply(query(data,data.get('intent',{})))
            if self.path=='/api/ai-summary':
                if data.get('consent') is not True:raise ValueError('Consent required before sending aggregate insights to AI')
                lines=data.get('lines',[])
                if not isinstance(lines,list) or len(lines)>30:raise ValueError('Summary limit exceeded')
                result=ai_complete('Summarize only the supplied computed observations into concise bullets. Return JSON object with key summary as a string. Do not invent figures or infer causality. Mention limitations when appropriate.',{'observations':lines})
                return self.json_reply({'summary':str(result.get('summary',''))})
            if self.path=='/api/ai-query':
                if data.get('consent') is not True:raise ValueError('Explicit consent is required to send header labels and question to AI')
                return self.json_reply(query(data,ai_intent(data.get('question',''),data.get('headers',[]))))
            return self.json_reply({'error':'Not found'},404)
        except Exception as e:self.json_reply({'error':str(e)},400)
if __name__=='__main__':
    print('CommandSheet local Python server: http://127.0.0.1:8765/analyst.html')
    ThreadingHTTPServer(('127.0.0.1',8765),Handler).serve_forever()
