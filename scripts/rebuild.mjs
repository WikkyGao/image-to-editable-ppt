/** Convert a measured page plan to editable PowerPoint objects. No OCR or network access. */
import fs from 'node:fs/promises';
import fsSync from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { pathToFileURL, fileURLToPath } from 'node:url';
import { Buffer } from 'node:buffer';

function pkg(name) {
  const require = createRequire(import.meta.url);
  const base = process.env.RUNTIME_NODE_MODULES || process.env.CODEX_PRIMARY_RUNTIME_NODE_MODULES;
  const opts = {paths: [process.cwd(), ...(base ? [path.dirname(base)] : [])]};
  return require.resolve(name, opts);
}
function check(ok, msg) { if (!ok) throw new Error(msg); }
function dims(a) { return Array.isArray(a) && a.length === 2 && a.every(x=>Number.isFinite(x)&&x>0); }
function inFrame(a, wh) {
  return Array.isArray(a) && a.length===4 && a.every(Number.isFinite) &&
    a[0]>=0 && a[1]>=0 && a[2]>0 && a[3]>0 &&
    a[0]+a[2]<=wh[0]+1e-5 && a[1]+a[3]<=wh[1]+1e-5;
}
function validate(page, no) {
  check(dims(page.size) && Array.isArray(page.items) && page.items.length, 'Incomplete page '+no);
  const ids=new Map();
  for (const i of page.items) {
    const key='Slide '+no+', '+i.id;
    check(typeof i.id==='string'&&i.id.trim()&&!ids.has(i.id), key+' missing/duplicate id');
    check(['text','node','photo','rule','link'].includes(i.kind),key+' unsupported kind');
    if(i.kind!=='link') check(inFrame(i.box,page.size),key+' invalid box');
    if(i.kind==='text'||i.kind==='node'){
      check(typeof i.text==='string'&&i.text.length&&Number.isFinite(i.fontPx)&&i.fontPx>0,key+' invalid text/font');
      check(!i.pad||(Array.isArray(i.pad)&&i.pad.length===4&&i.pad.every(n=>Number.isFinite(n)&&n>=0)),key+' invalid pad');
    }
    if(i.kind==='photo'){
      check(i.file||page.source,key+' no local image');
      check(i.file||i.crop,key+' specify a crop for a reference screenshot');
    }
    if(i.kind==='rule') check(i.fill,key+' missing fill');
    ids.set(i.id,i);
  }
  for(const i of page.items.filter(i=>i.kind==='link')){
    for(const end of [i.from,i.to]) check(['node','text'].includes(ids.get(end)?.kind),i.id+' unknown endpoint '+end);
    check(i.from!==i.to,i.id+' self loop');
  }
}
async function photo(page, item, dir) {
  const name = item.file || page.source;
  check(!/^[a-z][a-z0-9+.-]*:\/\//i.test(name),'Use a local asset');
  const file=path.resolve(dir,name);
  const sharp=(await import(pathToFileURL(pkg('sharp')).href)).default;
  const data=sharp(file);
  const {width,height,orientation}=await data.metadata();
  check(!orientation||orientation===1,'Use an upright source before measuring '+name);
  if(item.crop) {
    const [x,y,w,h]=item.crop;
    check(inFrame(item.crop,[width,height])&&item.crop.every(Number.isInteger),item.id+' invalid crop');
    if(!item.file) {
      check(width===page.size[0]&&height===page.size[1],'Reference pixels differ from measured size');
      check(w*h<width*height*.95,'Use isolated photo assets, never the full slide as an image');
    }
    data.extract({left:x,top:y,width:w,height:h});
  }
  return data.png().toBuffer();
}
export async function addPages(presentation,plan,dir=process.cwd()) {
  const target=plan.canvas||[1280,720];
  check(dims(target)&&Array.isArray(plan.pages)&&plan.pages.length,'Check canvas and pages');
  const assets=new Map();
  for(const [k,page] of plan.pages.entries()){
    validate(page,k+1);
    for(const item of page.items) if(item.kind==='photo') assets.set(item,await photo(page,item,dir));
  }
  const result=[];
  for(const page of plan.pages) {
    const [W,H]=target,[w,h]=page.size;
    const s=Math.min(W/w,H/h),dx=(W-w*s)/2,dy=(H-h*s)/2;
    const f=n=>Math.round(n*s*1e6)/1e6;
    const frame=([x,y,a,b])=>({left:dx+f(x),top:dy+f(y),width:f(a),height:f(b)});
    const slide=presentation.slides.add({width:W,height:H});
    slide.background.fill=page.background||'#FFFFFF';
    const nodes=new Map();
    for(const item of page.items){
      if(item.kind==='link') continue;
      const position=frame(item.box);
      if(item.kind==='photo'){
        const im=slide.images.add({blob:assets.get(item),contentType:'image/png',fit:item.fit||'contain',position,alt:item.alt||item.id});
        im.name=item.id;
        continue;
      }
      const shape=slide.shapes.add({
        name:item.id,geometry:item.kind==='text'?'textbox':(item.geometry||'rect'),position,
        fill:item.fill||'none',line:{style:'solid',fill:item.stroke||'none',width:item.stroke?f(item.strokePx??1):0}
      });
      if(item.kind==='rule') continue;
      const [left,top,right,bottom]=(item.pad||[0,0,0,0]).map(f);
      shape.text=item.text;
      shape.text.style={
        typeface:item.font||plan.font||'Microsoft YaHei',fontSize:f(item.fontPx),bold:!!item.bold,
        color:item.color||'#142F4D',alignment:item.align||(item.kind==='node'?'center':'left'),
        verticalAlignment:item.valign||'middle',autoFit:'none',wrap:item.wrap?'square':'none',
        insets:{left,top,right,bottom}
      };
      nodes.set(item.id,shape);
    }
    for(const i of page.items.filter(t=>t.kind==='link')){
      const link=slide.shapes.connect(nodes.get(i.from),nodes.get(i.to),{
        fromSide:i.fromSide||'right',toSide:i.toSide||'left',kind:i.route||'straight',
        line:{style:'solid',width:f(i.strokePx??2.4),fill:i.color||'#1066BA'},
        head:{type:i.head||'none'},tail:{type:i.tail||'stealth',width:'lg',length:'med'}
      });
      link.name=i.id;
    }
    result.push(slide);
  }
  return result;
}
async function main(){
  const [input,output]=process.argv.slice(2);
  check(input&&output&&/\.pptx$/i.test(output),'Usage: node rebuild.mjs plan.json draft.pptx');
  const plan=JSON.parse((await fs.readFile(input,'utf8')).replace(/^\uFEFF/,''));
  const {Presentation,PresentationFile}=await import(pathToFileURL(pkg('@oai/artifact-tool')).href);
  const [width,height]=plan.canvas||[1280,720];
  const deck=Presentation.create({slideSize:{width,height}});
  const slides=await addPages(deck,plan,path.dirname(path.resolve(input)));
  await fs.mkdir(path.dirname(path.resolve(output)),{recursive:true});
  const stem=output.slice(0,-5);
  const targets=[output,...slides.map((s,j)=>stem+'-'+(j+1)+'.png')];
  for(const file of targets) {
    try {await fs.access(file); throw new Error('Choose a new output name: '+file);}
    catch(e){if(e.code!=='ENOENT') throw e;}
  }
  for(const [i,slide] of slides.entries()){
    const preview=await deck.export({slide,format:'png',scale:1.5});
    await fs.writeFile(targets[i+1],Buffer.from(await preview.arrayBuffer()),{flag:'wx'});
  }
  await (await PresentationFile.exportPptx(deck)).save(output);
  console.log(JSON.stringify({slides:slides.length,canvas:[width,height],targets}));
}
function sameFile(a,b){
  try{return fsSync.realpathSync(a)===fsSync.realpathSync(b);}catch{return path.resolve(a)===path.resolve(b);}
}
if(process.argv[1]&&sameFile(process.argv[1],fileURLToPath(import.meta.url))){
  main().catch(e=>{console.error(e.message);process.exitCode=1;});
}
