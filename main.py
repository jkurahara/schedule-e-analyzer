import os, base64, json
from flask import Flask, request, jsonify, render_template_string
import anthropic

app = Flask(__name__)

# ── HTML served to users ───────────────────────────────────────────────────────
HTML = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>Schedule E Cash Flow Analyzer</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
  *{box-sizing:border-box;margin:0;padding:0}
  body{font-family:Arial,sans-serif;background:#f0f4f8;min-height:100vh;
       display:flex;flex-direction:column;align-items:center;padding:32px 16px}

  .logo-banner{width:100%;max-width:640px;display:flex;align-items:center;
    justify-content:center;margin-bottom:20px;min-height:70px;background:white;
    border-radius:12px;box-shadow:0 2px 12px rgba(0,0,0,.08);padding:16px 24px}
  .logo-banner img{max-height:60px;max-width:100%;object-fit:contain}

  .card{background:white;border-radius:12px;box-shadow:0 2px 12px rgba(0,0,0,.10);
        padding:32px;width:100%;max-width:640px;margin-bottom:24px}
  h1{color:#1F3864;font-size:22px;margin-bottom:4px}
  .subtitle{color:#666;font-size:13px;margin-bottom:24px}

  .dropzone{border:2px dashed #b0bec5;border-radius:10px;padding:40px;
    text-align:center;cursor:pointer;transition:all .2s;background:#fafbfc;position:relative}
  .dropzone:hover,.dropzone.drag-over{border-color:#1F3864;background:#e8edf4}
  .dropzone input[type=file]{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%}
  .dropzone-icon{font-size:40px;margin-bottom:10px}
  .dropzone-text{color:#555;font-size:14px}
  .dropzone-hint{color:#aaa;font-size:12px;margin-top:4px}

  #preview-wrap{margin-top:16px;display:none}
  #preview-wrap img{width:100%;border-radius:8px;border:1px solid #ddd;
    max-height:320px;object-fit:contain;background:#f8f8f8}
  .preview-label{font-size:12px;color:#888;margin-bottom:6px}

  #status{display:none;border-radius:8px;padding:14px 18px;font-size:14px;
          margin-top:16px;align-items:center;gap:10px}
  #status.processing{background:#e8edf4;color:#1F3864}
  #status.error{background:#fdecea;color:#b71c1c}
  #status.success{background:#e6f4ed;color:#1a7a4a}

  .spinner{width:18px;height:18px;flex-shrink:0;border:3px solid #c5d0e6;
    border-top-color:#1F3864;border-radius:50%;animation:spin .8s linear infinite}
  @keyframes spin{to{transform:rotate(360deg)}}

  button{padding:10px 20px;border:none;border-radius:8px;font-size:14px;
         font-weight:bold;cursor:pointer;transition:background .15s}
  .btn-success{background:#1a7a4a;color:white;width:100%;padding:14px;
               font-size:16px;margin-top:12px}
  .btn-success:hover{background:#155f39}
  .btn-success:disabled{background:#aaa;cursor:not-allowed}

  .results-table{width:100%;border-collapse:collapse;font-size:13px;margin-top:16px}
  .results-table th{background:#1F3864;color:white;padding:10px 12px;text-align:left}
  .results-table th:not(:first-child){text-align:right}
  .results-table td{padding:9px 12px;border-bottom:1px solid #eee}
  .results-table td:not(:first-child){text-align:right;font-family:monospace}
  .results-table tr:nth-child(even) td{background:#f8f9fc}
  .results-table tr.total td{background:#1F3864;color:white;font-weight:bold;border:none}
  .results-table tr.monthly td{background:#17375E;color:white;font-weight:bold;border:none}

  .section-title{font-size:16px;font-weight:bold;color:#1F3864;margin-bottom:4px}
  .divider{border:none;border-top:1px solid #eee;margin:20px 0}
</style>
</head>
<body>

<div class="logo-banner">
  <img src="data:image/png;base64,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" alt="Company Logo" />
</div>

<div class="card">
  <h1>Schedule E Cash Flow Analyzer</h1>
  <p class="subtitle">Upload a Schedule E screenshot &rarr; download an Excel cash flow summary instantly</p>

  <div class="dropzone" id="dropzone">
    <input type="file" id="file-input" accept="image/png,image/jpeg,image/gif,image/webp"
           onchange="handleFile(this.files[0])"/>
    <div class="dropzone-icon">📄</div>
    <div class="dropzone-text">Click to choose your Schedule E image, or drag &amp; drop it here</div>
    <div class="dropzone-hint">PNG &middot; JPG &middot; WEBP</div>
  </div>

  <div id="preview-wrap">
    <p class="preview-label">Selected image:</p>
    <img id="preview-img" src="" alt="Preview"/>
  </div>

  <div id="status">
    <div class="spinner" id="spinner" style="display:none"></div>
    <span id="status-text"></span>
  </div>

  <button class="btn-success" id="analyze-btn" onclick="analyze()" disabled>
    ⚡ Analyze &amp; Download Excel
  </button>
</div>

<div class="card" id="results-card" style="display:none">
  <p class="section-title">Results</p>
  <p style="font-size:12px;color:#888;margin-bottom:8px">Extracted from your Schedule E</p>
  <div id="results-table-wrap"></div>
  <hr class="divider"/>
  <button class="btn-success" onclick="downloadExcel()" style="margin-top:0">
    ⬇️ Download Excel Again
  </button>
</div>

<script>
let imageFile = null, lastExtracted = null;

const dz = document.getElementById('dropzone');
dz.addEventListener('dragover', e=>{e.preventDefault();dz.classList.add('drag-over')});
dz.addEventListener('dragleave', ()=>dz.classList.remove('drag-over'));
dz.addEventListener('drop', e=>{e.preventDefault();dz.classList.remove('drag-over');const f=e.dataTransfer.files[0];if(f)handleFile(f)});

function handleFile(file){
  if(!file) return;
  imageFile = file;
  const reader = new FileReader();
  reader.onload = e=>{
    document.getElementById('preview-img').src = e.target.result;
    document.getElementById('preview-wrap').style.display = 'block';
    document.getElementById('analyze-btn').disabled = false;
    hideStatus();
    document.getElementById('results-card').style.display = 'none';
  };
  reader.readAsDataURL(file);
}

function showStatus(type, msg){
  const box=document.getElementById('status'), txt=document.getElementById('status-text'), spin=document.getElementById('spinner');
  box.className=type; box.style.display='flex';
  txt.textContent=msg; spin.style.display=type==='processing'?'block':'none';
  box.scrollIntoView({behavior:'smooth',block:'nearest'});
}
function hideStatus(){ document.getElementById('status').style.display='none'; }

async function analyze(){
  if(!imageFile){ showStatus('error','⚠️ Please upload a Schedule E image first.'); return; }
  document.getElementById('analyze-btn').disabled = true;
  showStatus('processing','Reading your Schedule E — this takes about 10 seconds…');

  try {
    const form = new FormData();
    form.append('image', imageFile);
    const res = await fetch('/analyze', {method:'POST', body:form});
    const data = await res.json();
    if(!res.ok) throw new Error(data.error || 'Server error');
    lastExtracted = data;
    showStatus('success', `✅ Found ${data.properties.length} propert${data.properties.length===1?'y':'ies'} — downloading Excel now…`);
    showResultsTable(data);
    downloadExcel(data);
    document.getElementById('results-card').style.display = 'block';
    document.getElementById('results-card').scrollIntoView({behavior:'smooth'});
  } catch(err){
    showStatus('error', '❌ ' + err.message);
  } finally {
    document.getElementById('analyze-btn').disabled = false;
  }
}

function fmt(v){ return v==null?'-':'$'+Math.round(v).toLocaleString('en-US'); }
function fmtDec(v){ return v==null?'-':'$'+v.toFixed(2).replace(/\\B(?=(\\d{3})+(?!\\d))/g,','); }

function showResultsTable(data){
  const props=data.properties, cols=props.map(p=>`Property ${p.label}`);
  const lines=[
    ['Line 21 — Net Income','line21_net_income'],
    ['Line 9 — Insurance','line9_insurance'],
    ['Line 12 — Mortgage Interest','line12_mortgage_interest'],
    ['Line 16 — Property Taxes','line16_taxes'],
    ['Line 18 — Depreciation','line18_depreciation'],
  ];
  let html=`<table class="results-table"><thead><tr><th>Line Item</th>${cols.map(c=>`<th>${c}</th>`).join('')}</tr></thead><tbody>`;
  for(const [label,key] of lines) html+=`<tr><td>${label}</td>${props.map(p=>`<td>${fmt(p[key])}</td>`).join('')}</tr>`;
  const totals=props.map(p=>[p.line21_net_income,p.line9_insurance,p.line12_mortgage_interest,p.line16_taxes,p.line18_depreciation].reduce((s,v)=>s+(v||0),0));
  html+=`<tr class="total"><td>Net Real Estate Cash Flow</td>${totals.map(t=>`<td>${fmt(t)}</td>`).join('')}</tr>`;
  html+=`<tr class="monthly"><td>12 Month Average (Annual &divide; 12)</td>${totals.map(t=>`<td>${fmtDec(t/12)}</td>`).join('')}</tr>`;
  html+='</tbody></table>';
  document.getElementById('results-table-wrap').innerHTML=html;
}

function downloadExcel(data){
  data=data||lastExtracted; if(!data) return;
  const props=data.properties;
  const DB='FF1F3864',TE='FF17375E',WH='FFFFFFFF',BL='FF0070C0',LG='FFF2F2F2',LB='FFEBF3FB';
  function cell(v,o={}){
    const c={v,t:typeof v==='number'?'n':'s'};
    c.s={font:{name:'Arial',sz:o.sz||10,bold:!!o.bold,color:{rgb:o.color||'FF000000'}},
         fill:o.fill?{patternType:'solid',fgColor:{rgb:o.fill}}:undefined,
         alignment:{horizontal:o.align||'left',vertical:'center',wrapText:!!o.wrap},
         border:{top:{style:'thin',color:{rgb:'FFD0D0D0'}},bottom:{style:'thin',color:{rgb:'FFD0D0D0'}},
                 left:{style:'thin',color:{rgb:'FFD0D0D0'}},right:{style:'thin',color:{rgb:'FFD0D0D0'}}}};
    if(o.numFmt) c.z=o.numFmt; return c;
  }
  const wb=XLSX.utils.book_new(), ws={};
  const NUM='$#,##0;($#,##0);"-"', NUM2='$#,##0.00;($#,##0.00);"-"', n=props.length;
  ws['A1']=cell('Schedule E — Net Real Estate Cash Flow Analysis',{bold:true,sz:13,color:WH,fill:DB,align:'center'});
  for(let i=1;i<=n;i++) ws[XLSX.utils.encode_cell({r:0,c:i})]=cell('',{fill:DB});
  ws['A2']=cell('Line Item',{bold:true,sz:11,color:WH,fill:DB});
  props.forEach((p,i)=>{ ws[XLSX.utils.encode_cell({r:1,c:i+1})]=cell(`Property ${p.label}`,{bold:true,sz:11,color:WH,fill:DB,align:'center'}); });
  ws['A3']=cell('Property Address',{bold:true,sz:9});
  props.forEach((p,i)=>{ ws[XLSX.utils.encode_cell({r:2,c:i+1})]=cell(p.address||'',{sz:9,color:BL,fill:LB,align:'center',wrap:true}); });
  const lines=[['Line 21 — Net Income','line21_net_income'],['Line 9  — Insurance','line9_insurance'],['Line 12 — Mortgage Interest','line12_mortgage_interest'],['Line 16 — Property Taxes','line16_taxes'],['Line 18 — Depreciation','line18_depreciation']];
  lines.forEach(([label,key],li)=>{
    const r=li+3, fill=r%2===0?LG:'FFFFFFFF';
    ws[XLSX.utils.encode_cell({r,c:0})]=cell(label,{fill});
    props.forEach((p,pi)=>{ ws[XLSX.utils.encode_cell({r,c:pi+1})]=cell(p[key]||0,{color:BL,fill,align:'right',numFmt:NUM}); });
  });
  const totals=props.map(p=>[p.line21_net_income,p.line9_insurance,p.line12_mortgage_interest,p.line16_taxes,p.line18_depreciation].reduce((s,v)=>s+(v||0),0));
  ws['A9']=cell('Net Real Estate Cash Flow',{bold:true,color:WH,fill:DB});
  props.forEach((_,i)=>{ ws[XLSX.utils.encode_cell({r:8,c:i+1})]=cell(totals[i],{bold:true,color:WH,fill:DB,align:'right',numFmt:NUM}); });
  ws['A10']=cell('12 Month Average  (Annual ÷ 12)',{bold:true,color:WH,fill:TE});
  props.forEach((_,i)=>{ ws[XLSX.utils.encode_cell({r:9,c:i+1})]=cell(totals[i]/12,{bold:true,color:WH,fill:TE,align:'right',numFmt:NUM2}); });
  ws['A11']=cell('Source: IRS Schedule E',{sz:8,color:'FF888888'});
  for(let i=1;i<=n;i++) ws[XLSX.utils.encode_cell({r:10,c:i})]=cell('',{});
  ws['!merges']=[{s:{r:0,c:0},e:{r:0,c:n}},{s:{r:10,c:0},e:{r:10,c:n}}];
  ws['!ref']=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:10,c:n}});
  ws['!cols']=[{wch:36},...props.map(()=>({wch:22}))];
  ws['!rows']=[{hpt:28},{hpt:28},{hpt:40},...Array(7).fill({hpt:20}),{hpt:14}];
  XLSX.utils.book_append_sheet(wb,ws,'Schedule E Cash Flow');
  const buf=XLSX.write(wb,{bookType:'xlsx',type:'array',cellStyles:true});
  const blob=new Blob([buf],{type:'application/octet-stream'});
  const url=URL.createObjectURL(blob), a=document.createElement('a');
  a.href=url; a.download='Schedule_E_Cash_Flow.xlsx'; a.click(); URL.revokeObjectURL(url);
}
</script>
</body>
</html>"""

# ── Routes ─────────────────────────────────────────────────────────────────────
@app.route('/')
def index():
    return render_template_string(HTML)

@app.route('/analyze', methods=['POST'])
def analyze():
    api_key = os.environ.get('ANTHROPIC_API_KEY', '')
    if not api_key:
        return jsonify({'error': 'API key not configured on the server.'}), 500

    file = request.files.get('image')
    if not file:
        return jsonify({'error': 'No image uploaded.'}), 400

    image_data  = base64.standard_b64encode(file.read()).decode()
    media_type  = file.content_type or 'image/png'

    prompt = """Extract Schedule E real estate data from this image.
Return ONLY valid JSON in this exact structure (no markdown, no explanation):
{
  "properties": [
    {
      "label": "A",
      "address": "<full address from the form>",
      "line21_net_income": <number or null>,
      "line9_insurance": <number or null>,
      "line12_mortgage_interest": <number or null>,
      "line16_taxes": <number or null>,
      "line18_depreciation": <number or null>
    }
  ]
}
Include one object per property column shown. Use null for blank cells. Numbers are plain integers, no commas."""

    client  = anthropic.Anthropic(api_key=api_key)
    message = client.messages.create(
        model='claude-sonnet-4-6',
        max_tokens=1024,
        messages=[{
            'role': 'user',
            'content': [
                {'type': 'image', 'source': {'type': 'base64', 'media_type': media_type, 'data': image_data}},
                {'type': 'text',  'text': prompt}
            ]
        }]
    )

    raw = message.content[0].text.strip()
    if raw.startswith('```'):
        raw = raw.replace('```json', '').replace('```', '').strip()

    return jsonify(json.loads(raw))

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 8080))
    app.run(host='0.0.0.0', port=port)
