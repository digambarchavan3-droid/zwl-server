const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  ImageRun, Header, Footer, AlignmentType, HeadingLevel, BorderStyle,
  WidthType, ShadingType, VerticalAlign, PageNumberElement, PageBreak,
  LevelFormat
} = require('docx');
const fs = require('fs');
const path = require('path');

const jsonPath = process.argv[2];
if (!jsonPath) { console.error('Usage: node zwl_report_from_json.js <data.json>'); process.exit(1); }
const D = JSON.parse(fs.readFileSync(jsonPath, 'utf8'));
const CLIENT = D.client;
const CALCS  = D.calcs;
const T2     = D.table2;
const T3     = D.table3;
const CHARTS = D.charts;
const OUT    = D.outputDir;

const CII_BLUE = '1F3864', ACCENT = '2E75B6', CII_LIGHT = 'D6E4F0', TW = 9026;
const bd = {style:BorderStyle.SINGLE,size:4,color:'B0C4DE'};
const bds = {top:bd,bottom:bd,left:bd,right:bd};

function hCell(t,w,fill=CII_BLUE){
  return new TableCell({borders:bds,width:{size:w,type:WidthType.DXA},
    shading:{fill,type:ShadingType.CLEAR},verticalAlign:VerticalAlign.CENTER,
    margins:{top:80,bottom:80,left:120,right:120},
    children:[new Paragraph({alignment:AlignmentType.CENTER,children:[
      new TextRun({text:String(t),bold:true,color:fill===CII_BLUE?'FFFFFF':'000000',size:18,font:'Arial'})
    ]})]});
}
function dCell(t,w,o={}){
  return new TableCell({borders:bds,width:{size:w,type:WidthType.DXA},
    shading:{fill:o.fill||'FFFFFF',type:ShadingType.CLEAR},verticalAlign:VerticalAlign.CENTER,
    margins:{top:60,bottom:60,left:120,right:120},
    children:[new Paragraph({alignment:o.center?AlignmentType.CENTER:AlignmentType.LEFT,
      children:[new TextRun({text:String(t||''),size:18,font:'Arial',bold:o.bold||false})]})]});
}
function blankCell(w,fill='FFFFFF'){
  return new TableCell({borders:bds,width:{size:w,type:WidthType.DXA},
    shading:{fill,type:ShadingType.CLEAR},margins:{top:60,bottom:60,left:120,right:120},
    children:[new Paragraph({children:[new TextRun({text:'',size:18,font:'Arial'})]})]});
}
const rb = i => i%2===0?'F5F9FF':'FFFFFF';
const para=(t,o={})=>new Paragraph({alignment:o.align||AlignmentType.JUSTIFIED,spacing:{before:80,after:120,line:276},children:[new TextRun({text:t,font:'Arial',size:o.size||20,bold:o.bold||false,color:o.color||'000000',italics:o.italic||false})]});
const h1=t=>new Paragraph({heading:HeadingLevel.HEADING_1,spacing:{before:300,after:150},children:[new TextRun({text:t,font:'Arial',size:28,bold:true,color:CII_BLUE})]});
const h2=t=>new Paragraph({heading:HeadingLevel.HEADING_2,spacing:{before:200,after:100},children:[new TextRun({text:t,font:'Arial',size:22,bold:true,color:ACCENT})]});
const h3=t=>new Paragraph({spacing:{before:160,after:80},children:[new TextRun({text:t,font:'Arial',size:20,bold:true})]});
const sp=(n=1)=>Array.from({length:n},()=>new Paragraph({children:[new TextRun('')]}));
const bp=()=>new Paragraph({children:[new PageBreak()]});
const cap=t=>new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:60,after:160},children:[new TextRun({text:t,font:'Arial',size:18,bold:true,italics:true})]});
const note=t=>para(t,{size:17,color:'555555'});
const bul=t=>new Paragraph({numbering:{reference:'bullets',level:0},spacing:{before:40,after:40},children:[new TextRun({text:t,font:'Arial',size:20})]});
const num=t=>new Paragraph({numbering:{reference:'numbers',level:0},spacing:{before:40,after:40},children:[new TextRun({text:t,font:'Arial',size:20})]});
const tc=t=>new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:60,after:60},children:[new TextRun({text:t,font:'Arial',size:20,bold:true})]});
const ip=(data,w,h)=>new Paragraph({alignment:AlignmentType.CENTER,children:[new ImageRun({data,transformation:{width:w,height:h},type:'png'})]});
const li=p=>p&&fs.existsSync(p)?fs.readFileSync(p):null;

function T1(){
  const c1=3200,c2=5826;
  const active=T2.filter(r=>r.qty>0).map((r,i)=>`${i+1}. ${r.stream}`).join('\n');
  const rows=[['Company Name',CLIENT.name],['Assessment Year',CLIENT.assessmentYear],
    ['Overall Diversion Rate Achieved',`> ${CALCS.overallDR}%`],
    ['Verification Report Number',CLIENT.reportNumber],
    ['Waste Categories Assessed',active],['Non-conformities',''],['Improvement Areas','']];
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:[c1,c2],
    rows:rows.map((r,i)=>new TableRow({children:[
      new TableCell({borders:bds,width:{size:c1,type:WidthType.DXA},
        shading:{fill:i===0?CII_BLUE:CII_LIGHT,type:ShadingType.CLEAR},
        margins:{top:80,bottom:80,left:120,right:120},
        children:[new Paragraph({children:[new TextRun({text:r[0],font:'Arial',size:18,bold:true,color:i===0?'FFFFFF':'000000'})]})] }),
      new TableCell({borders:bds,width:{size:c2,type:WidthType.DXA},
        shading:{fill:'FFFFFF',type:ShadingType.CLEAR},margins:{top:80,bottom:80,left:120,right:120},
        children:r[1].split('\n').map(l=>new Paragraph({children:[new TextRun({text:l,font:'Arial',size:18})]}))})
    ]}))});
}

function T2tbl(){
  const cols=[380,1900,1100,3346,1300];
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:cols,rows:[
    new TableRow({tableHeader:true,children:[hCell('S.No.',cols[0]),hCell('Waste Stream',cols[1]),hCell('Quantity (MT)',cols[2]),hCell('Disposal Method',cols[3]),hCell('Diversion Rate (%)',cols[4])]}),
    ...T2.map((r,i)=>new TableRow({children:[
      dCell(r.isNA?'—':r.sno,cols[0],{center:true,fill:rb(i)}),
      dCell(r.stream,cols[1],{fill:rb(i)}),
      dCell(r.isNA?'NA':(+r.qty).toFixed(2),cols[2],{center:true,fill:rb(i)}),
      dCell(r.method,cols[3],{fill:rb(i)}),
      dCell(r.dr,cols[4],{center:true,bold:true,fill:rb(i)}),
    ]})),
    new TableRow({children:[dCell('',cols[0],{fill:CII_LIGHT}),dCell('TOTAL',cols[1],{bold:true,fill:CII_LIGHT}),dCell((+CALCS.grandTotal).toFixed(2),cols[2],{bold:true,center:true,fill:CII_LIGHT}),dCell('',cols[3],{fill:CII_LIGHT}),dCell(`> ${CALCS.overallDR}%`,cols[4],{bold:true,center:true,fill:CII_LIGHT})]})
  ]});
}

function T3tbl(){
  const cols=[380,1900,1400,1400,880+1066];
  const active=T2.filter(r=>r.qty>0&&r.counts5R);
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:cols,rows:[
    new TableRow({tableHeader:true,children:[hCell('Sl.No.',cols[0]),hCell('Waste Stream',cols[1]),hCell('Quantity (MT)',cols[2]),hCell('5R Diversion Rate (%)',cols[3]),hCell('Certification',cols[4])]}),
    ...active.map((r,i)=>new TableRow({children:[dCell(i+1,cols[0],{center:true,fill:rb(i)}),dCell(r.stream,cols[1],{fill:rb(i)}),dCell((+r.qty).toFixed(2),cols[2],{center:true,fill:rb(i)}),dCell(r.dr,cols[3],{center:true,bold:true,fill:rb(i)}),dCell(CALCS.certification,cols[4],{center:true,fill:rb(i)})]})),
    new TableRow({children:[dCell('',cols[0],{fill:CII_LIGHT}),dCell('Overall 5R Rate',cols[1],{bold:true,fill:CII_LIGHT}),dCell((+CALCS.grandTotal).toFixed(2),cols[2],{bold:true,center:true,fill:CII_LIGHT}),dCell(`> ${CALCS.overall5R}%`,cols[3],{bold:true,center:true,fill:CII_LIGHT}),dCell(`${CALCS.certification}/${CALCS.classRating}`,cols[4],{bold:true,center:true,fill:CII_LIGHT})]})
  ]});
}

function T4tbl(){
  const cols=[300,1700,1100,1200,1100,1100,1426];
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:cols,rows:[
    new TableRow({tableHeader:true,children:[hCell('S.No.',cols[0]),hCell('Waste Stream',cols[1]),hCell('Reuse (%)',cols[2]),hCell('Repurpose (%)',cols[3]),hCell('Recycle (%)',cols[4]),hCell('Recover (%)',cols[5]),hCell('Reduce (Y-o-Y)',cols[6])]}),
    ...T3.map((r,i)=>new TableRow({children:[dCell(i+1,cols[0],{center:true,fill:rb(i)}),dCell(r.stream,cols[1],{fill:rb(i)}),dCell(r.reuse,cols[2],{center:true,fill:rb(i)}),dCell(r.repurpose,cols[3],{center:true,fill:rb(i)}),dCell(r.recycle,cols[4],{center:true,fill:rb(i)}),dCell(r.recover,cols[5],{center:true,fill:rb(i)}),dCell(r.reduce,cols[6],{center:true,fill:rb(i)})]}))
  ]});
}

function T5tbl(){
  const cols=[1600,800,800,1100,1200,1100,1200,1126];
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:cols,rows:[
    new TableRow({tableHeader:true,children:[hCell('Waste Stream',cols[0]),hCell('Qty (MT)',cols[1]),hCell('% Total',cols[2]),hCell('Vendor Agreement',cols[3]),hCell('Vendor–Sub Vendor',cols[4]),hCell('Movement Proof',cols[5]),hCell('Vendor Authorization',cols[6]),hCell('Final Processor Decl.',cols[7])]}),
    new TableRow({children:[dCell('All Diverted Streams',cols[0],{fill:'F5F9FF'}),dCell('—',cols[1],{center:true,fill:'F5F9FF'}),dCell('—',cols[2],{center:true,fill:'F5F9FF'}),dCell('✓ Mandatory',cols[3],{center:true,bold:true,fill:'F5F9FF'}),dCell('✓ If applicable',cols[4],{center:true,fill:'F5F9FF'}),dCell('✓ Mandatory',cols[5],{center:true,bold:true,fill:'F5F9FF'}),dCell('✓ Mandatory',cols[6],{center:true,bold:true,fill:'F5F9FF'}),dCell('✓ Mandatory',cols[7],{center:true,bold:true,fill:'F5F9FF'})]})
  ]});
}

function T6tbl(){
  const cols=[700,900,1400,6026];
  const lv=[{l:'L1',c:'FF0000',s:'No Traceability',d:'No documentary evidence beyond internal records'},{l:'L2',c:'FFC000',s:'Limited Traceability',d:'Dispatch records available; downstream verification not established'},{l:'L3',c:'92D050',s:'Partial Traceability',d:'Regulatory authorization verified; end-use documentation not available'},{l:'L4',c:'00B050',s:'Full Traceability',d:'Formal declaration from final waste processor for waste utilization'}];
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:cols,rows:[
    new TableRow({tableHeader:true,children:[hCell('Level',cols[0]),hCell('Colour',cols[1]),hCell('Status',cols[2]),hCell('Description',cols[3])]}),
    ...lv.map((l,i)=>new TableRow({children:[
      dCell(l.l,cols[0],{center:true,bold:true,fill:rb(i)}),
      new TableCell({borders:bds,width:{size:cols[1],type:WidthType.DXA},shading:{fill:l.c,type:ShadingType.CLEAR},margins:{top:60,bottom:60,left:60,right:60},children:[new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:' ',font:'Arial',size:18})]})]}),
      dCell(l.s,cols[2],{bold:true,fill:rb(i)}),dCell(l.d,cols[3],{fill:rb(i)})
    ]}))
  ]});
}

function T7tbl(){
  const active=T2.filter(r=>r.qty>0);
  const tot=active.reduce((s,r)=>s+(+r.qty),0);
  const cols=[1500,760,760,1100,1100,1000,1000,806];
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:cols,rows:[
    new TableRow({tableHeader:true,children:[hCell('Waste Stream',cols[0]),hCell('Qty (MT)',cols[1]),hCell('% Total',cols[2]),hCell('Client–Vendor Agmt',cols[3]),hCell('Vendor–Sub Vendor',cols[4]),hCell('Movement Proof',cols[5]),hCell('Vendor Auth.',cols[6]),hCell('Final Processor Decl.',cols[7])]}),
    ...active.map((r,i)=>new TableRow({children:[
      dCell(r.stream,cols[0],{fill:rb(i)}),
      dCell((+r.qty).toFixed(2),cols[1],{center:true,fill:rb(i)}),
      dCell(tot>0?((+r.qty)/tot*100).toFixed(1)+'%':'—',cols[2],{center:true,fill:rb(i)}),
      blankCell(cols[3],rb(i)),blankCell(cols[4],rb(i)),blankCell(cols[5],rb(i)),blankCell(cols[6],rb(i)),blankCell(cols[7],rb(i))
    ]}))
  ]});
}

function T8tbl(){
  const cols=[2800,2200,4026];
  const crit=CALCS.certification==='Platinum'?99:CALCS.certification==='Gold'?95:90;
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:cols,rows:[
    new TableRow({tableHeader:true,children:[hCell('Parameter',cols[0]),hCell('Outcome',cols[1]),hCell('Remark',cols[2])]}),
    new TableRow({children:[dCell('Overall Diversion Rate (%)',cols[0],{fill:'F5F9FF'}),dCell(`> ${CALCS.overallDR}%`,cols[1],{center:true,bold:true,fill:'F5F9FF'}),dCell(`Meets ${CALCS.certification} Criteria (≥${crit}%)`,cols[2],{fill:'F5F9FF'})]}),
    new TableRow({children:[dCell('5R Diversion Rate (%)',cols[0]),dCell(`> ${CALCS.overall5R}%`,cols[1],{center:true,bold:true}),dCell(`${CALCS.classRating} Rating Achieved`,cols[2])]}),
    new TableRow({children:[dCell('Traceability Status',cols[0],{fill:'F5F9FF'}),blankCell(cols[1],'F5F9FF'),blankCell(cols[2],'F5F9FF')]}),
    new TableRow({children:[dCell('Certification Level',cols[0],{bold:true,fill:CII_LIGHT}),dCell(`${CALCS.certification} – ${CALCS.classRating}`,cols[1],{bold:true,center:true,fill:CII_LIGHT}),blankCell(cols[2],CII_LIGHT)]})
  ]});
}

function InvTbl(){
  const cols=[380,2200,1400,1400,1400,1246];
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:cols,rows:[
    new TableRow({tableHeader:true,children:[hCell('S.No.',cols[0]),hCell('Waste Stream',cols[1]),hCell('Generated (MT)',cols[2]),hCell('Diverted (MT)',cols[3]),hCell('Landfilled (MT)',cols[4]),hCell('DR (%)',cols[5])]}),
    ...T2.map((r,i)=>new TableRow({children:[dCell(r.sno,cols[0],{center:true,fill:rb(i)}),dCell(r.stream,cols[1],{fill:rb(i)}),dCell(r.isNA?'NA':(+r.qty).toFixed(2),cols[2],{center:true,fill:rb(i)}),dCell(r.isNA?'NA':(+r.qty).toFixed(2),cols[3],{center:true,fill:rb(i)}),dCell(r.isNA?'NA':'0.00',cols[4],{center:true,fill:rb(i)}),dCell(r.dr,cols[5],{center:true,bold:true,fill:rb(i)})]})),
    new TableRow({children:[dCell('',cols[0],{fill:CII_LIGHT}),dCell('TOTAL',cols[1],{bold:true,fill:CII_LIGHT}),dCell((+CALCS.grandTotal).toFixed(2),cols[2],{bold:true,center:true,fill:CII_LIGHT}),dCell((+CALCS.grandTotal).toFixed(2),cols[3],{bold:true,center:true,fill:CII_LIGHT}),dCell('0.00',cols[4],{bold:true,center:true,fill:CII_LIGHT}),dCell(`> ${CALCS.overallDR}%`,cols[5],{bold:true,center:true,fill:CII_LIGHT})]})
  ]});
}

async function generate(){
  const pieO=li(CHARTS.overall_pie), bar=li(CHARTS.bar_5r);
  const sub={};
  ['HAZARDOUS_WASTE','PLASTIC_WASTE','MSW_DRY','MSW_WET','BMW'].forEach(k=>{const i=li(CHARTS[`sub_${k}`]);if(i)sub[k]=i;});

  function subSection(key,figN,label){
    const row=T2.find(r=>r.key===key);
    if(!row||!row.subRows||row.subRows.length<2)return[];
    const tot=row.subRows.reduce((s,r)=>s+(+r.qty),0);
    const desc=row.subRows.map(r=>`${r.desc}: ${(+r.qty).toFixed(2)} MT (${tot>0?((+r.qty)/tot*100).toFixed(1):0}%)`).join('; ')+'.';
    const parts=[h3(`${row.stream} — Sub-category Composition`),para(desc)];
    if(sub[key]){parts.push(ip(sub[key],400,260));parts.push(cap(`Figure ${figN}: ${label} — ${CLIENT.shortName} (${CLIENT.assessmentYear})`));}
    return parts;
  }

  const doc=new Document({
    numbering:{config:[
      {reference:'bullets',levels:[{level:0,format:LevelFormat.BULLET,text:'\u2022',alignment:AlignmentType.LEFT,style:{paragraph:{indent:{left:720,hanging:360}}}}]},
      {reference:'numbers',levels:[{level:0,format:LevelFormat.DECIMAL,text:'%1.',alignment:AlignmentType.LEFT,style:{paragraph:{indent:{left:720,hanging:360}}}}]},
    ]},
    styles:{default:{document:{run:{font:'Arial',size:20}}},paragraphStyles:[
      {id:'Heading1',name:'Heading 1',basedOn:'Normal',next:'Normal',quickFormat:true,run:{size:28,bold:true,font:'Arial',color:CII_BLUE},paragraph:{spacing:{before:300,after:150},outlineLevel:0}},
      {id:'Heading2',name:'Heading 2',basedOn:'Normal',next:'Normal',quickFormat:true,run:{size:22,bold:true,font:'Arial',color:ACCENT},paragraph:{spacing:{before:200,after:100},outlineLevel:1}},
    ]},
    sections:[
      {properties:{page:{size:{width:11906,height:16838},margin:{top:1440,right:1440,bottom:1440,left:1440}}},
        children:[...sp(3),
          new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:'Draft Report',font:'Arial',size:40,bold:true,color:CII_BLUE})]}),
          ...sp(1),new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:'Zero Waste to Landfill Assessment',font:'Arial',size:44,bold:true,color:CII_BLUE})]}),
          ...sp(2),new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:'Submitted to',font:'Arial',size:26,bold:true})]}),
          ...sp(1),new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:CLIENT.name,font:'Arial',size:32,bold:true,color:CII_BLUE})]}),
          ...sp(2),new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:'Prepared by',font:'Arial',size:22})]}),
          ...sp(1),new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:'CII-ITC Centre of Excellence for Sustainable Development',font:'Arial',size:26,bold:true,color:CII_BLUE})]}),
          new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:'Confederation of Indian Industry',font:'Arial',size:24,bold:true,color:CII_BLUE})]}),
          ...sp(1),new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:'2nd Floor, Thapar House, 124 Janpath, New Delhi-110 001',font:'Arial',size:20})]}),
          ...sp(3),new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:CLIENT.assessmentDate,font:'Arial',size:24,bold:true})]}),
        ]},
      {properties:{page:{size:{width:11906,height:16838},margin:{top:1440,right:1440,bottom:1440,left:1440}}},
        headers:{default:new Header({children:[new Paragraph({border:{bottom:{style:BorderStyle.SINGLE,size:6,color:ACCENT,space:1}},children:[new TextRun({text:'ZWL Assessment Report  |  ',font:'Arial',size:16,color:'666666'}),new TextRun({text:`${CLIENT.shortName}, ${CLIENT.assessmentYear}`,font:'Arial',size:16,bold:true,color:CII_BLUE})]})]})},
        footers:{default:new Footer({children:[new Paragraph({border:{top:{style:BorderStyle.SINGLE,size:6,color:ACCENT,space:1}},alignment:AlignmentType.CENTER,children:[new TextRun({text:'CII-ITC Centre of Excellence for Sustainable Development  |  Page ',font:'Arial',size:16,color:'666666'}),new PageNumberElement()]})]})},
        children:[
          h1('Disclaimer'),
          para(`This report has been prepared by CII-ITC Centre of Excellence for Sustainable Development (CII CESD), New Delhi, with reasonable skill, care, and diligence in accordance with the terms of the contract with ${CLIENT.name}.`),
          para('CII CESD disclaims any liability beyond the scope of the agreed contract. This report is strictly confidential and intended solely for ZWL evaluation purposes.'),
          para('Copyright @ 2026 Confederation of Indian Industry'),bp(),
          h1('Executive Summary'),
          para(CLIENT.siteDescription),...sp(1),
          new Paragraph({spacing:{before:80,after:80},children:[new TextRun({text:'Key Performance Indicators:',font:'Arial',size:22,bold:true,color:CII_BLUE})]}),
          bul(`Total Waste Generated: ${(+CALCS.grandTotal).toFixed(2)} MT (${CLIENT.assessmentYear})`),
          bul(`Overall Waste Diversion Rate: > ${CALCS.overallDR}%`),
          bul(`5R Performance Score: > ${CALCS.overall5R}%`),
          bul(`Certification: ${CALCS.certification} Certification under ${CALCS.classRating} ZWL Rating`),...sp(1),
          new Paragraph({spacing:{before:80,after:80},children:[new TextRun({text:'Areas for Improvement:',font:'Arial',size:22,bold:true,color:CII_BLUE})]}),
          num('Strengthen traceability documentation for off-site diverted waste streams.'),
          num('Establish E-Waste and Battery Waste management plan with authorized vendor identification.'),
          num('Enhance vendor compliance documentation and periodic vendor audit program.'),
          num('Implement comprehensive 5R-aligned waste inventory reporting monthly.'),
          bp(),
          h1('Chapter 1: Introduction'),
          h2('1.1 Overview of Solid Waste Management'),
          para('Effective waste management is critical for environmental sustainability. Solid wastes can be classified into municipal solid waste, bio-medical waste, construction and demolition waste, e-waste, plastic waste, battery waste, industrial waste, and hazardous waste.'),
          para('The concept of "Zero Waste to Landfill" (ZWL) prioritizes waste recovery and resource efficiency, aligning with national regulatory frameworks.'),
          h2('1.2 CII Zero Waste to Landfill (ZWL) Assessment Program'),
          para('CII\'s ZWL Assessment Program helps organizations quantify waste types and volumes, evaluate collection and treatment practices, and recommend waste management strategies.'),
          para(`The ZWL assessment for ${CLIENT.shortName} was assigned to CII in ${CLIENT.assessmentDate}.`),
          h2(`1.3 About ${CLIENT.shortName}`),
          para(CLIENT.siteDescription),
          para('[PLACEHOLDER: Insert aerial / site photograph here]',{color:'CC0000',size:18}),
          cap(`Figure 1: Site View of ${CLIENT.name}`),
          h2('1.4 Objectives'),
          para(`The primary objective was to evaluate waste management practices at ${CLIENT.shortName} to achieve Zero Waste to Landfill certification.`),
          bul('Validate waste diversion rates and compliance with ZWL requirements.'),
          bul(`Assess waste generation trends (${CLIENT.assessmentYear}) and review waste processing records.`),
          bul('Identify gaps and recommend improvements in waste management practices.'),
          bul('Verify vendor compliance and end-of-life waste tracking mechanisms.'),...sp(1),
          note('Note: The ZWL audit was based on available records and observations during the site visit; no independent measurements or analyses were conducted.'),bp(),
          h1('Chapter 2: ZWL Assessment and Verification'),
          h2(`2.1 Waste Generation at ${CLIENT.shortName}`),
          para(`Waste originates from multiple operational sources at ${CLIENT.shortName}. Total waste generated during ${CLIENT.assessmentYear} was ${(+CALCS.grandTotal).toFixed(2)} MT across all assessed categories.`),...sp(1),
          ...(pieO?[ip(pieO,480,320),cap(`Figure 2: Overall Waste Composition — ${CLIENT.shortName} (${CLIENT.assessmentYear})`)]:[]),
          h2('2.2 Detailed Composition of Different Waste Categories'),
          para('Sub-category composition of key waste streams is presented below.'),...sp(1),
          ...subSection('MSW_DRY',3,'MSW (Dry) Sub-category Composition'),
          ...subSection('HAZARDOUS_WASTE',4,'Hazardous Waste Sub-category Composition'),
          ...subSection('BMW',5,'Bio-Medical Waste Sub-category Composition'),
          ...subSection('PLASTIC_WASTE',6,'Plastic Waste Sub-category Composition'),
          ...subSection('MSW_WET',7,'MSW (Wet) Sub-category Composition'),
          h2('2.3 Waste Handling Practices'),
          para(`${CLIENT.shortName} follows systematic procedures for waste collection, segregation, storage, and disposal using color-coded bins and designated collection points.`),
          para('[PLACEHOLDER: Add site-specific handling observations from your site visit]',{color:'CC0000',size:18}),
          h2('2.4 Processing and Disposal'),
          ...T2.filter(r=>r.qty>0).map(r=>bul(`${r.stream}: ${r.method}.`)),
          h2('2.5 ZWL Assessment Findings'),
          para(`The ZWL assessment confirmed that ${CLIENT.shortName} meets ZWL certification requirements with an overall diversion rate of > ${CALCS.overallDR}% for ${CLIENT.assessmentYear}.`),...sp(1),
          tc('Table 1: ZWL Assessment Findings'),T1(),
          note('Note: Non-conformities and Improvement Areas to be completed by assessor based on site visit observations.'),...sp(1),
          h2('2.6 Category-wise Waste Diversion Performance'),
          para(`All assessed waste streams achieved high diversion rates during ${CLIENT.assessmentYear}.`),...sp(1),
          tc(`Table 2: Category-wise Waste Generation and Diversion Rates at ${CLIENT.shortName}`),T2tbl(),
          note('Note: All DRs capped at 99.9%. BMW diversion through CBWTF is legally mandated — counted in DR but excluded from 5R score.'),...sp(1),
          h2('2.7 Performance of 5R Diversion Metric'),
          para('The 5R Performance Score measures waste diversion through Refuse, Reduce, Reuse, Recycle, and Recover strategies.'),...sp(1),
          ...(bar?[ip(bar,520,300),cap(`Figure ${Object.keys(sub).length+3}: 5R Diversion Performance — ${CLIENT.shortName} (${CLIENT.assessmentYear})`)]:[]),...sp(1),
          tc('Table 3: 5R Diversion Performance by Stream'),T3tbl(),...sp(1),
          h2('2.8 5R Diversion Breakup'),
          para('The 5R breakup provides a stream-wise view of diversion strategies applied.'),...sp(1),
          tc('Table 4: 5R Waste Diversion Break-up'),T4tbl(),
          note('Note: "Reduce" reported independently only when waste generation decreases year-on-year. BMW excluded from 5R metrics.'),...sp(1),
          h2('2.9 Traceability Assessment of Diverted Waste Streams'),
          para('This section assesses traceability of all diverted waste streams to ensure transparency and accountability in downstream waste handling.'),
          h3('2.9.1 Mandatory Documentation Requirements'),...sp(1),
          tc('Table 5: Mandatory Documentation Matrix for Traceability Assessment'),T5tbl(),
          note('✓ = Mandatory Requirement   |   N/A = Not Applicable'),...sp(1),
          h3('2.9.2 Traceability Level Classification'),...sp(1),
          tc('Table 6: Traceability Level Classification Criteria'),T6tbl(),...sp(1),
          h3('2.9.3 Traceability Assessment Findings'),
          para(`Assessor to complete documentation status columns (✓ / ✗ / N/A) based on records verified during site visit.`),...sp(1),
          tc('Table 7: Traceability Assessment Findings'),T7tbl(),
          note('✓ = Available   ✗ = Not Available   N/A = Not Applicable'),...sp(1),bp(),
          h1('Chapter 3: Recommendations'),
          h2('3.1 Opportunities for Improvement'),
          num('Track and report end-use of major waste items post-recycling. Obtain vendor declarations confirming no by-products go to landfill.'),
          num('Develop waste management plan for E-Waste and Battery Waste with authorized vendor identification per applicable rules.'),
          num('Conduct periodic vendor assessments including document verification, annual return reviews, and surprise site visits.'),
          num('Ensure timely disposal of stored waste. Enhance storage facility design per government guidelines.'),
          num('Implement 5R-aligned waste inventory reporting with accurate weighing and monthly record-keeping.'),
          para('[PLACEHOLDER: Add site-specific recommendations from assessment observations]',{color:'CC0000',size:18}),
          h2('3.2 Key Performance Indicators (KPIs)'),
          bul('Waste Diversion Rate (%): Track annually.'),
          bul('Material Flow Documentation: 100% of vendors to provide documentation.'),
          bul('Vendor Audit Completion Rate: Periodic assessment of all active vendors.'),
          bul('5R Metrics Reporting: All streams reported monthly.'),
          h2('3.3 ZWL Assessment Conclusion'),
          para(`The ZWL assessment for ${CLIENT.name} confirmed compliance with ZWL certification standards. The facility diverted > ${CALCS.overallDR}% of all waste generated during ${CLIENT.assessmentYear}, with a 5R performance score of > ${CALCS.overall5R}%.`),
          para(`${CLIENT.shortName} is recommended for ${CALCS.certification} Certification under ${CALCS.classRating} ZWL Rating.`),...sp(1),
          tc('Table 8: ZWL Performance Outcome Summary'),T8tbl(),
          note('Note: Traceability Status and Remark to be completed by assessor based on documentation review findings.'),bp(),
          h1('Annexure 1: Methodology'),
          h2('Waste Diversion Rate'),
          para('Waste diversion rate is the percentage of waste redirected from landfills through recycling, composting, reuse, and recovery.'),
          new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:120,after:120},children:[new TextRun({text:'DR (%) = 1 – [(Mass Landfilled + Mass Incinerated without Energy Recovery) / Mass Generated] × 100',font:'Arial',size:20,bold:true,color:CII_BLUE})]}),
          h2('5R Diversion Metric'),
          new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:120,after:120},children:[new TextRun({text:'5R Performance (%) = [Waste diverted through 5R / Total Waste Generated] × 100',font:'Arial',size:20,bold:true,color:CII_BLUE})]}),
          h2('Certification Criteria'),...sp(1),
          new Table({width:{size:TW,type:WidthType.DXA},columnWidths:[4513,4513],rows:[new TableRow({children:[hCell('Certificate Category',4513),hCell('Waste Diversion Rate',4513)]}),new TableRow({children:[dCell('Platinum',4513,{bold:true}),dCell('> 99% diversion',4513)]}),new TableRow({children:[dCell('Gold',4513,{bold:true}),dCell('> 95% diversion',4513)]}),new TableRow({children:[dCell('Silver',4513,{bold:true}),dCell('> 90% diversion',4513)]})]}),
          ...sp(1),
          new Table({width:{size:TW,type:WidthType.DXA},columnWidths:[4513,4513],rows:[new TableRow({children:[hCell('Special Recognition Class',4513),hCell('5R Diversion (%)',4513)]}),new TableRow({children:[dCell('Class I',4513,{bold:true}),dCell('> 70%',4513)]}),new TableRow({children:[dCell('Class II',4513,{bold:true}),dCell('> 50%',4513)]}),new TableRow({children:[dCell('Class III',4513,{bold:true}),dCell('> 30%',4513)]}),new TableRow({children:[dCell('Class IV',4513,{bold:true}),dCell('Up to 30%',4513)]})]}),bp(),
          h1('Annexure 2: Applicable Regulations'),...sp(1),
          new Table({width:{size:TW,type:WidthType.DXA},columnWidths:[800,8226],rows:[new TableRow({children:[hCell('S.No.',800),hCell('Environment Regulation',8226)]}),
            ...['The Environment (Protection) Act 1986/Amended 1991 and Rules 1986/Amended 2009/2018/2020','The Water (Prevention and Control of Pollution) Act, 1974 and Rules, 1975','The Air (Prevention and Control of Pollution) Act 1981 and Rules 1982','The Hazardous and Other Wastes (Management and Transboundary Movement) Rules, 2016 and amendments till date','The Bio-Medical Waste Management Rules, 2016 and amendments till date','The Solid Waste Management Rules, 2016 and amendments till date','The Plastic Waste Management Rules, 2016 and amendments till date','The E-Waste (Management) Rules, 2022 and amendments till date','The Batteries (Management and Handling) Rules, 2022 and amendments till date','Construction and Demolition Waste Management Rules, 2016 and amendments till date']
            .map((r,i)=>new TableRow({children:[dCell(i+1,800,{center:true,fill:rb(i)}),dCell(r,8226,{fill:rb(i)})]}))
          ]}),bp(),
          h1('Annexure 3: Waste Inventory Summary'),
          para(`Summary of waste generation and diversion at ${CLIENT.shortName} for ${CLIENT.assessmentYear}.`),...sp(1),
          InvTbl(),
        ]}
    ]
  });

  const buf=await Packer.toBuffer(doc);
  const safe=`${CLIENT.shortName}_${CLIENT.assessmentYear}`.replace(/[\/\\:*?"<>|]/g,'-');
  const outFile=path.join(OUT,`ZWL_Report_${safe}.docx`);
  fs.writeFileSync(outFile,buf);
  console.log(`Report saved: ${outFile}`);
}
generate().catch(e=>{console.error('ERROR:',e.message);process.exit(1);});
