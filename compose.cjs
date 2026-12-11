// Independent free-layout renderer. Fixed institutional templates use deck.py.
const fs=require('node:fs'), path=require('node:path'),Pptx=require('pptxgenjs');
const [plan,out]=process.argv.slice(2);
const a=JSON.parse(fs.readFileSync(plan,'utf8').replace(/^\uFEFF/,''));
const ppt=new Pptx();ppt.layout='LAYOUT_WIDE';ppt.author='Research Seminar';ppt.company='';ppt.subject=a.topic;ppt.title=a.topic;
const font=a.font||'Microsoft YaHei';
ppt.theme={headFontFace:font,bodyFontFace:font,lang:'zh-CN'};
const navy='112F60',blue='193F8F',bright='2762AF',pale='EBF1FA',ice='F5F8FC',muted='435B78',ink='122845',white='FFFFFF',red='982E38',edge='C4D2E5';
const W=13.33333;
if(a.allow_relayout!==true||a.slides.length!==a.count||a.slides.reduce((t,s)=>t+s.seconds,0)>a.seconds)throw Error('Check mandate, page count and timing');
const manifest=[],notes=[];let slide,boxes;
function text(t,x,y,w,h,pt=17,c=ink,b=false,align='left',name='text'){
 if(typeof t==='string'&&t.includes(String.fromCharCode(92)+'n'))throw Error('literal newline escape');if(typeof t!=='string'||!t.trim())throw Error('missing '+name);
 pt=name==='claim'?Math.max(28,pt):['source','folio','ordinal','section number'].includes(name)?Math.max(14,pt):['band','lead','synthesis','series'].includes(name)?Math.max(16,pt):Math.max(18,pt);
 boxes.push({name,t,x,y,w,h,pt});
 slide.addText(t,{x,y,w,h,margin:0,fontFace:font,fontSize:pt,bold:b,color:c,align,valign:'middle',paraSpaceAfter:0,paraSpaceBefore:0,breakLine:false,objectName:name,lang:'zh-CN',wrap:true,isTextBox:true});
}
function rect(x,y,w,h,c,type='rect'){slide.addShape(ppt.ShapeType[type],{x,y,w,h,line:{transparency:100},fill:{color:c},radius:0})}
function line(x,y,w,h,c=edge,pt=1){slide.addShape('line',{x,y,w,h,line:{color:c,width:pt}})}
function bar(t,x,y,w){rect(x,y,w,.44,blue);text(t,x+.13,y,w-.26,.44,16,white,true,'left','band')}
function image(f,x,y,w,h){
 const file=path.resolve(path.dirname(plan),f);const data=fs.readFileSync(file);
 if(data.toString('ascii',1,4)!=='PNG')throw Error('PNG required');
 const ratio=data.readUInt32BE(16)/data.readUInt32BE(20),ww=Math.min(w,ratio*h),hh=ww/ratio;
 slide.addImage({path:file,x:x+(w-ww)/2,y:y+(h-hh)/2,w:ww,h:hh,altText:f});}
function rows(entries,x,y,w,h){
 const step=h/entries.length;
 entries.forEach(([label,body],i)=>{
 let yy=y+i*step;
 rect(x,yy+.06,.36,.36,blue,'ellipse');text(String(i+1),x,yy+.06,.36,.36,12,white,true,'center','ordinal');
 text(label,x+.48,yy,w-.49,.47,16,navy,true);
 text(body,x+.48,yy+.45,w-.54,step-.51,18,ink);
 if(i<entries.length-1)line(x,yy+step-.03,w,0);
 });}
function table(m,x,y,w,h){
 const n=m.rows.length;
 if(!m.rows.every(r=>r.length===m.rows[0].length))throw Error('ragged table');
 const data=m.rows.map((r,i)=>r.map((v,j)=>({text:String(v),options:{fill:{color:i===0?blue:i===m.emphasis?'DDEBFA':i%2?ice:white},color:i===0?white:i===m.emphasis&&j===m.focusColumn?red:j===0?blue:ink,bold:!i||j===0||i===m.emphasis}})));
 slide.addTable(data,{x,y,w,h,rowH:h/n,colW:m.widths?.map(v=>w*v),autoPage:false,margin:[.035,.07,.035,.07],fontFace:font,fontSize:Math.max(18,m.size||18),align:'center',valign:'middle',border:{type:'solid',pt:.65,color:edge},paraSpaceAfter:0,objectName:'evidence-table'});}
function plot(o,x,y,w,h){
 const data=o.values.map((v,i)=>({name:o.names[i],labels:o.labels,values:v}));
 slide.addChart(ppt.ChartType.bar,data,{x,y,w,h,barDir:'col',barGrouping:'clustered',showValue:true,dataLabelPosition:'outEnd',dataLabelFormatCode:'0.00',dataLabelFormatBold:true,dataLabelFormatFontSize:17,dataLabelFormatFontFace:font,dataLabelColor:navy,chartColors:data.length===1?o.labels.map((_,i)=>i===o.labels.length-1?blue:'7DA7D6'):['7DA7D6',blue],showLegend:data.length>1,legendPos:'b',legendFontSize:13,catAxisLabelFontFace:font,catAxisLabelFontSize:15,catAxisLabelColor:ink,valAxisMinVal:0,valAxisMaxVal:o.max,valAxisLabelFontSize:14,valAxisLabelFontFace:font,valAxisLabelColor:muted,valGridLine:{color:'DFE6EF',size:.6},showCatName:false,showBorder:false,showTitle:false,gapSizePct:65,showCatAxisTitle:false});}
function header(s,i){
 rect(.5,.18,.68,.54,navy);text(s.sec,.5,.18,.68,.54,18,white,true,'center');
 text(s.section,1.35,.22,6,.45,17,blue,true,'left','series');
 text(a.series||a.topic,7.5,.22,5.3,.44,16,muted,false,'right','series');line(.5,.76,12.32,0,edge);
 text(s.title,.48,.82,12.38,.69,29,navy,true,'left','claim');
 rect(.5,1.58,12.32,.59,s.intervalPlot?navy:pale);text(s.lead,.63,1.59,12.06,.56,17,s.intervalPlot?white:navy,!!s.intervalPlot,'left','lead');
 line(.5,2.18,12.32,0,edge,.9);
 rect(.5,6.32,12.32,.6,ice);rect(.5,6.32,1.51,.6,navy);text(s.tag||'结论',.5,6.32,1.51,.6,16,white,true,'center','band');
 text(s.take,2.16,6.32,10.57,.59,17,navy,true,'left','synthesis');
 text(s.source,.51,6.975,11.08,.39,14,muted,false,'left','source');
 text(String(i+1).padStart(2,'0')+'  /  '+a.count,11.7,6.985,1.1,.35,14,blue,true,'right','folio');
 rect(0,7.43,W,.07,blue);
}
function journal(s){
 const d=s.data;
 if(s.type==='overview'){
  if(d.image){
   image(d.image,.52,2.26,6.3,1.81);
   line(.5,4.11,6.36,0);
  }else{bar(d.label,.5,2.36,6.42);
  text(d.paper,.52,2.92,6.34,1.06,21,navy,true);}
  d.meta.forEach(([k,v],i)=>{const y=4.11+i*.52;text(k,.52,y,1.21,.47,17,blue,true);text(v,1.76,y,5.14,.47,18,ink)});
  bar(d.route,7.18,2.36,5.64);
  d.points.forEach((v,i)=>{const y=2.94+i*.64;text('0'+(i+1),7.25,y,.54,.53,17,blue,true);text(v,7.85,y,4.97,.53,18,ink);line(7.21,y+.57,5.56,0)});
 }else if(s.type==='triptych'){
  d.columns.forEach(([k,v,b,c],i)=>{const x=.5+4.16*i;
   bar(k,x,2.37,4);text(v,x+.08,3.02,3.84,.68,25,navy,true,'center');
   text(b,x+.13,3.9,3.74,1.13,18,ink);line(x+.13,5.13,3.74,0);
   text(c,x+.12,5.24,3.76,.88,18,blue,true);
   if(i<2)line(x+4.08,2.93,0,3.07)
  });
 }else if(s.type==='review'){
  bar(d.label,.5,2.4,7.58);
  d.points.forEach(([k,v],i)=>{let y=2.95+1.07*i;
   text(k,.53,y,2.03,.98,18,blue,true);text(v,2.63,y,5.37,.98,18,ink);line(.5,y+1,7.58,0)});
  rect(8.32,2.4,4.5,3.72,ice);text(d.focus,8.58,2.61,4,.55,20,navy,true);
  text(d.text,8.58,3.29,3.97,1.65,19,ink);text(d.end,8.58,4.98,3.97,.95,18,blue,true);
 }else if(s.type==='paired'){
  bar(d.label,.5,2.38,7.63);bar(d.focus,8.36,2.38,4.46);
  const pos=v=>2.22+5.58*(v-d.min)/(d.max-d.min);
  d.pairs.forEach(([k,u,v],j)=>{let y=3.24+.69*j;
   if(Math.min(u,v)<d.min||Math.max(u,v)>d.max)throw Error('off-scale');
   text(k,.53,y-.25,1.58,.5,17,ink,true);
   line(pos(Math.min(u,v)),y,Math.abs(pos(v)-pos(u)),0,'A8BFDE',3);
   for(const [n,sign,col] of [[u,-1,muted],[v,1,blue]]){
    rect(pos(n)-.08,y-.08,.16,.16,col,'ellipse');
    text(String(n),pos(n)+(sign<0?-.68:.14),y-.26,.54,.52,18,col,true,'center')
   }
  });
  text(d.legend,.5,5.71,7.63,.46,16,muted,true,'center','lead');
  text(d.value,8.48,3.16,4.2,.73,28,blue,true,'center');
  text(d.explain,8.63,4.04,3.94,1.87,18,ink);
 }else if(s.type==='exhibit'){
  const w=s.w||6;
  d.points.forEach(([k,v],j)=>{const y=2.4+j*1.24;
   text(k,.52,y,w-.31,.44,18,blue,true);text(v,.52,y+.44,w-.24,.75,18,ink);if(j<2)line(.5,y+1.21,w-.13,0)});
  if(d.image){image(d.image,.62+w,2.32,12.17-w,3.3);text(d.caption,.62+w,5.7,12.17-w,.43,16,muted,false,'center','lead')}
  else table(d,.73+w,2.44,12.09-w,3.61)
 }else return false;
 return true;
}
function evidenceView(s){
 if(journal(s))return true;
 const t=s.type;
 if(s.intervalPlot?.insights){
   const {min,max,ref,insights,label}=s.intervalPlot,xx=v=>1.96+2.36*(v-min)/(max-min);
   if(!(min<ref&&ref<max&&insights.length===2))throw Error('plot inputs');
   bar(label,.5,2.38,4.16);bar(s.intervalPlot.tableTitle,4.8,2.38,4.44);bar(s.intervalPlot.reading,9.38,2.38,3.44);
   const rr=s.rows,step=3.19/rr.length,top=2.94;
   table({...s,rows:rr,widths:[.34,.19,.47]},4.8,top,4.44,3.19);
   text('组别',.5,top,1.3,step,16,blue,true,'center','band');
   for(const v of [min,ref,max])text(String(v),xx(v)-.31,top,.62,step,16,blue,true,'center','band');
   line(xx(ref),top+step,0,3.19-step,muted,1.4);
   rr.slice(1).forEach(([group,v,pair],j)=>{
    const [lo,hi]=pair.split('–').map(Number),m=Number(v),cy=top+(j+1.5)*step;
    if(!(min<=lo&&lo<=m&&m<=hi&&hi<=max))throw Error('invalid interval');
    text(group,.48,cy-.25,1.42,.5,16,ink,true,'center','band');
    line(xx(lo),cy,xx(hi)-xx(lo),0,blue,3);
    for(const k of [lo,hi])line(xx(k),cy-.074,0,.148,blue,1.4);
    rect(xx(m)-.066,cy-.066,.132,.132,navy,'ellipse')
   });
   insights.forEach(([k,v],j)=>{const y=2.99+j*1.61;text(k,9.48,y,3.29,.42,18,blue,true);text(v,9.48,y+.45,3.29,1.04,18,ink);if(!j)line(9.45,y+1.54,3.29,0)});
 }else if(s.intervalPlot){
   const {min,max,ref,label}=s.intervalPlot,xx=v=>7.87+(v-min)/(max-min)*4.44;
   if(!(min<ref&&ref<max))throw Error('invalid reference');
   const rr=s.rows.map(r=>r.slice(0,3)),step=3.42/rr.length;
   table({...s,rows:rr,widths:[.33,.24,.43]},.5,2.49,6.68,3.42);
   text(label,7.42,2.46,5.33,.42,16,navy,true,'center','band');
   const y=2.49+step;
   line(xx(ref),y,0,5.91-y,muted,1.3);
   rr.slice(1).forEach(([group,v,pair],j)=>{
    const [lo,hi]=pair.split('–').map(Number),m=Number(v),cy=y+(j+.5)*step;
    if(!(min<=lo&&lo<=m&&m<=hi&&hi<=max))throw Error('invalid interval');
    line(xx(lo),cy,xx(hi)-xx(lo),0,blue,3);
    for(const k of [lo,hi])line(xx(k),cy-.085,0,.17,blue,1.5);
    rect(xx(m)-.078,cy-.078,.156,.156,navy,'ellipse')
   });
   line(xx(min),5.91,4.44,0);
   for(const k of [min,ref,max])text(String(k),xx(k)-.37,5.91,.74,.31,14,muted,k===ref,'center','folio');
 }else if(t==='difference'){
   const r=s.data;
   text(r.caption,.5,2.4,7.7,.44,18,navy,true);
   table(r,.5,3.05,7.75,2.78);
   line(8.57,2.55,0,3.34,edge,1.2);
   text(r.focus,8.88,2.56,3.9,.48,18,muted,true);
   text(r.value,8.86,3.43,1.72,.92,38,blue,true);
   text(r.unit,10.55,3.68,2.17,.57,20,blue,true);
   text(r.math,8.91,4.77,3.9,.58,18,ink);
 }else if(t==='formula'){
   const d=s.data;
   rect(.5,2.44,5.58,3.49,ice);
   text(d.label,.8,2.75,4.96,.51,18,blue,true);
   text(d.equation,.79,3.54,5.1,.76,30,navy,true);
   text(d.explain,.81,4.6,4.92,1.07,18,ink);
   image(d.image,6.52,2.39,6.15,3.22);
   text(d.caption,6.4,5.66,6.35,.39,16,muted,false,'center','lead');
 }else if(t==='wideFigure'){
   image(s.data.image,.52,2.32,12.29,3.23);
   s.data.keys.forEach((v,k)=>text(v,.5+k*6.22,5.6,6.12,.47,18,blue,true,'center'));
 }else if(t==='ladder'){
   s.data.steps.forEach(([k,v,b],i)=>{
     let x=.51+i*3.12;
     text(k,x,2.57,2.91,.46,18,muted,true,'center');
     text(v,x,3.22,2.91,.8,30,i===1?blue:navy,true,'center');
     rect(x+.2,4.2,2.51,.047,i===1?blue:edge);
     text(b,x+.02,4.54,2.87,1.14,18,ink,false,'center');
     if(i<3)rect(x+2.86,3.49,.32,.24,'91AECE','rightArrow');
   });
 }else if(t==='contrast'){
   s.data.columns.forEach(([k,v,b,c],i)=>{
     const x=.5+i*6.28;
     rect(x,2.48,6.04,3.45,i?ice:navy);
     text(k,x+.3,2.76,5.43,.47,18,i?blue:'D1E4FA',true);
     text(v,x+.29,3.41,5.47,.92,36,i?blue:white,true);
     text(b,x+.31,4.49,5.43,.48,18,i?ink:white,true);
     text(c,x+.31,5.04,5.44,.67,16,i?muted:'D1E4FA',false,'left','lead');
   });
 }else return false;
 return true;
}
function panel(o,x,y,w,h){
 if(o.image)image(o.image,x,y,w,h);
 else if(o.rows)table(o,x,y,w,h);
 else if(o.chart)plot(o.chart,x,y,w,h);
 else if(o.bullets)rows(o.bullets,x+.08,y,w-.16,h);
 else if(o.hero){text(o.hero,x+.08,y+.02,w-.16,h*.36,29,blue,true,'center');text(o.math,x+.06,y+h*.4,w-.12,h*.23,18,ink,true,'center');rect(x+.04,y+h*.7,w-.08,h*.29,pale);text(o.caption,x+.15,y+h*.7,w-.3,h*.29,14,navy,false,'center')}
 else throw Error('unknown panel');
}
for(const [i,s] of a.slides.entries()){
 if(!s.ids?.length||!s.notes||!s.seconds||!s.title||!s.source)throw Error('incomplete page '+(i+1));
 slide=ppt.addSlide();boxes=[];slide.background={color:white};
 if(s.type==='cover'){
 rect(0,0,W,6.44,navy);rect(0,6.44,W,.08,'729CD4');
 if(a.coverStyle==="network"){
 for(let k=0;k<3;k++)for(let j=0;j<5;j++)for(let z=0;z<5;z++){
 const x=8.66+k*1.25,y=1.05+j*.99+(k%2?.39:0),v=1.05+z*.99+((k+1)%2?.39:0);
 slide.addShape('line',{x,y:Math.min(y,v),w:1.25,h:Math.abs(v-y),flipV:v<y,line:{color:'305D96',width:.7}})}
 for(let k=0;k<4;k++)for(let j=0;j<5;j++)rect(8.58+k*1.25,.97+j*.99+(k%2?.39:0),.16,.16,k===j?'DBECFF':'75A6DD','ellipse');
 }else if(a.coverImage){
 rect(8.65,1.01,4.13,4.33,white);image(a.coverImage,8.78,1.14,3.87,4.07);
 text(a.coverCaption,8.42,5.42,4.54,.59,14,white,false,'center','source');
 }
 text(a.series,.72,.64,7.66,.53,17,'B4D4F6',true);
 text(s.title,.68,1.68,7.84,1.96,34,white,true,'left','claim');line(.73,4.06,7.37,0,'7FA6D5');
 text(s.lead,.73,4.37,7.64,.73,19,white,true);text(s.sub,.73,5.2,7.71,.5,14,'C0D9F7');
 text(s.source,.72,6.54,11.92,.88,14,navy,false,'left','source');
 }else{
 header(s,i);
 if(evidenceView(s)){}else if(s.type==='split'){
 const w=s.w||7.32,v=12.08-w;
 if(s.left.image&&s.enlarge){
 bar(s.right.title,.74+w,2.43,v);image(s.left.image,.5,2.28,w,3.43);text(s.left.title,.5,5.72,w,.43,16,muted,false,'center','lead');
 panel(s.right,.74+w,3,v,3.08);
 }else{
 bar(s.left.title,.5,2.48,w);bar(s.right.title,.74+w,2.48,v);
 panel(s.left,.5,3.04,w,3.04);panel(s.right,.74+w,3.04,v,3.04);}
 }else if(s.type==='table')table(s,.5,2.52,12.32,3.52);
 else if(s.type==='sequence'){
 s.steps.forEach(([name,symbol,body],k)=>{
 const x=.5+k*4.17;rect(x,2.61,4.0,.68,[bright,blue,navy][k],'chevron');
 text(name,x+.25,2.62,3.36,.64,17,white,true,'center');
 text(symbol,x+.05,3.57,3.88,.8,21,blue,true,'center');
 line(x+.23,4.55,3.52,0);text(body,x+.19,4.73,3.61,1.12,16,ink,false,'center')});
 }else if(s.type==='summary'){
 s.items.forEach(([k,v,b],j)=>{let y=2.48+1.23*j;rect(.5,y,2.08,1.09,[bright,blue,navy][j]);text(k,.55,y,1.98,1.09,16,white,true,'center');rect(2.58,y,10.24,1.09,ice);text(v,2.84,y,4.24,1.09,17,blue,true);text(b,7.26,y,5.33,1.09,15,ink)});
 }else throw Error('unknown page type');
 }
 const speech=[s.notes,s.bridge].filter(Boolean).join('\n');
 slide.addNotes(speech+'\n\n'+s.source+'\n'+s.ids.join(' · ')+'\n'+(s.qa||''));
 notes.push('## '+(i+1)+'  '+s.title.replace(/\n/g,'')+'  ('+s.seconds+' s)\n\n'+speech+(s.qa?'\n\n'+s.qa:'')+'\n\n'+s.source);
 manifest.push({page:i+1,title:s.title,source:s.source,ids:s.ids,figures:s.figures||[],tables:s.tables||[],seconds:s.seconds,boxes});
}
fs.mkdirSync(out,{recursive:true});
fs.writeFileSync(path.join(out,'speaker.md'),notes.join('\n\n'));
fs.writeFileSync(path.join(out,'map.json'),JSON.stringify(manifest,null,2));
ppt.writeFile({fileName:path.join(out,'deck.pptx')}).catch(e=>{console.error(e.message);process.exitCode=1})