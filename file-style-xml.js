(function(root){
  'use strict';
  const descendants=(node,name)=>node?Array.from(node.getElementsByTagName('*')).filter(n=>n.localName===name):[];
  const child=(node,name)=>Array.from(node?.childNodes||[]).find(n=>n.nodeType===1&&n.localName===name);
  function parse(text){const doc=new DOMParser().parseFromString(text,'application/xml');if(descendants(doc,'parsererror').length)throw new Error('スライドXMLが不正です。');return doc;}
  function records(doc){
    const tree=descendants(doc,'spTree')[0];if(!tree)throw new Error('図形情報がありません。');
    return Array.from(tree.childNodes).filter(n=>n.nodeType===1&&['sp','pic','graphicFrame','grpSp','cxnSp','contentPart'].includes(n.localName)).map((node,order)=>{
      const props=descendants(node,'cNvPr')[0],x=descendants(node,'xfrm')[0],off=x&&child(x,'off'),ext=x&&child(x,'ext');
      return {node,order,id:props?.getAttribute('id'),name:props?.getAttribute('name'),box:off&&ext?{left:+off.getAttribute('x')/12700,top:+off.getAttribute('y')/12700,width:+ext.getAttribute('cx')/12700,height:+ext.getAttribute('cy')/12700}:null};
    });
  }
  function match(list,target){
    const kind=target.type==='Image'?'pic':'sp';
    list=list.filter(record=>record.node.localName===kind);
    const same=r=>r.box&&['left','top','width','height'].every(k=>Math.abs(r.box[k]-target[k])<.15);
    let found=list.filter(r=>r.id===String(target.id)&&same(r)&&(r.name===target.name||r.order===target.zOrderPosition));
    if(found.length!==1)found=list.filter(r=>r.name===target.name&&same(r));
    if(found.length!==1)found=list.filter(same);
    if(found.length>1)found=found.filter(r=>r.order===target.zOrderPosition);
    if(found.length!==1)throw new Error('図形を照合できません。グループを解除して再試行してください。');
    return found[0];
  }
  function imageCrop(node){
    const fill=child(node,'blipFill');
    const crop=child(fill,'srcRect');
    return ['l','t','r','b'].map(edge=>{
      const value=crop?.getAttribute(edge)||'0';
      return value.endsWith('%')?Number(value.slice(0,-1))*1000:Number(value);
    });
  }
  function embeddedPicture(node){
    const blip=child(child(node,'blipFill'),'blip');
    return blip&&Array.from(blip.attributes).some(attr=>attr.localName==='embed'&&attr.namespaceURI&&attr.value);
  }
  function isMedia(node){
    const props=child(child(node,'nvPicPr'),'nvPr');
    return ['videoFile','audioFile','quickTimeFile','media'].some(name=>descendants(props,name).length);
  }
  function ensurePictureGeometry(doc,props){
    const current=child(props,'prstGeom');
    if(current)return current;
    const custom=child(props,'custGeom');
    const transform=child(props,'xfrm');
    const namespace=(custom||transform)?.namespaceURI;
    const prefix=(custom||transform)?.prefix;
    if(!namespace)throw new Error('画像のトリミング枠を確認できません。');
    const geom=doc.createElementNS(namespace,prefix?`${prefix}:prstGeom`:'prstGeom');
    if(custom)props.replaceChild(geom,custom);
    else props.insertBefore(geom,transform.nextSibling);
    return geom;
  }
  function coverImage(doc,r,operation){
    const node=r.node,props=child(node,'spPr'),xfrm=child(props,'xfrm');
    const fill=child(node,'blipFill'),stretch=child(fill,'stretch'),rect=child(stretch,'fillRect');
    const geom=child(props,'prstGeom');
    if(!embeddedPicture(node)||isMedia(node)||!stretch||!xfrm||
      (geom&&geom.getAttribute('prst')!=='rect')||child(props,'custGeom')||
      Number(xfrm.getAttribute('rot'))%21600000||
      (rect&&['l','t','r','b'].some(k=>parseFloat(rect.getAttribute(k)))))throw new Error('回転や特殊な切り抜きのない、埋め込み画像を選択してください。');
    const w=operation.width,h=operation.height,ratio=r.box.width/r.box.height;
    const [l,t,right,b]=imageCrop(node);
    const visibleX=100000-l-right,visibleY=100000-t-b;
    if(![ratio,w,h,visibleX,visibleY].every(n=>Number.isFinite(n)&&n>0))throw new Error('画像の寸法を取得できません。');
    const dx=(1-Math.min(1,w/h/ratio))*visibleX/2,dy=(1-Math.min(1,h/w*ratio))*visibleY/2;
    const crop=[l+dx,t+dy,right+dx,b+dy].map(Math.round);
    if(crop[0]+crop[2]>=100000||crop[1]+crop[3]>=100000)throw new Error('画像のトリミング範囲が小さすぎます。');
    let src=child(fill,'srcRect');
    if(!src){
      src=doc.createElementNS(stretch.namespaceURI,stretch.prefix?stretch.prefix+':srcRect':'srcRect');
      fill.insertBefore(src,stretch);
    }
    ['l','t','r','b'].forEach((k,i)=>src.setAttribute(k,String(crop[i])));
    const off=child(xfrm,'off'),ext=child(xfrm,'ext');
    off.setAttribute('x','0');off.setAttribute('y','0');
    ext.setAttribute('cx',String(Math.round(w*12700)));ext.setAttribute('cy',String(Math.round(h*12700)));
    return {order:r.order,cover:true,picture:true,crop,box:{left:0,top:0,width:w,height:h}};
  }
  async function transform(base64,targets,operation){
    if(operation.kind!=='cover'&&(operation.kind!=='round'||!Number.isFinite(operation.value)||operation.value<0))throw new Error('指定値が不正です。');
    const zip=await JSZip.loadAsync(base64,{base64:true}),paths=Object.keys(zip.files).filter(p=>/^ppt\/slides\/slide\d+\.xml$/.test(p));
    if(paths.length!==1)throw new Error('1スライドずつ処理してください。');
    const doc=parse(await zip.file(paths[0]).async('string')),list=records(doc),checks=[];let skipped=0;
    const seen=new Set();
    for(const target of targets){
      const r=match(list,target);if(seen.has(r.order))continue;seen.add(r.order);
      if(operation.kind==='cover'){
        checks.push(coverImage(doc,r,operation));continue;
      }
      const node=r.node,body=child(node,'txBody'),props=child(node,'spPr');
      const picture=target.type==='Image';
      let geom=child(props,'prstGeom');
      if(picture?(!props||!embeddedPicture(node)||isMedia(node)):!['rect','roundRect'].includes(geom?.getAttribute('prst'))){
        skipped++;
        continue;
      }
      const short=Math.min(r.box.width,r.box.height);
      if(!Number.isFinite(short)||short<=0)throw new Error('画像または図形のサイズを取得できません。');
      if(operation.value>short/2+1e-7)throw new Error('登録半径が収まらない画像または図形があります。小さい半径を登録してください。');
      if(picture)geom=ensurePictureGeometry(doc,props);
      const ns=geom.namespaceURI;
      const qualified=name=>geom.prefix?`${geom.prefix}:${name}`:name;
      geom.setAttribute('prst','roundRect');
      let guides=child(geom,'avLst');
      if(!guides){
        guides=doc.createElementNS(ns,qualified('avLst'));
        geom.insertBefore(guides,geom.firstChild);
      }
      while(guides.firstChild)guides.removeChild(guides.firstChild);
      const adjustment=Math.round(operation.value/short*100000);
      const guide=doc.createElementNS(ns,qualified('gd'));
      guide.setAttribute('name','adj');
      guide.setAttribute('fmla',`val ${adjustment}`);
      guides.appendChild(guide);
      checks.push({
        order:r.order,value:adjustment,text:descendants(body,'t').map(n=>n.textContent).join(''),
        ...(picture?{picture:true,box:r.box,crop:imageCrop(node)}:{}),
      });
    }
    if(!checks.length)throw new Error('スライドに埋め込まれた画像、または四角形を選択してください。');
    zip.file(paths[0],new XMLSerializer().serializeToString(doc));
    // Keep unrelated ZIP members untouched. Hyperlink validation/remapping is out of scope.
    return {base64:await zip.generateAsync({type:'base64',compression:'DEFLATE'}),checks,count:checks.length,skipped};
  }
  async function verify(base64,checks){
    const zip=await JSZip.loadAsync(base64,{base64:true}),path=Object.keys(zip.files).find(p=>/^ppt\/slides\/slide\d+\.xml$/.test(p));
    if(!path)throw new Error('挿入結果を確認できません。');
    const doc=parse(await zip.file(path).async('string')),list=records(doc);
    for(const check of checks){
      const record=list[check.order];
      const node=record?.node;
      if(!node)throw new Error('挿入後の画像または図形がありません。');
      if(check.picture){
        if(node.localName!=='pic'||!embeddedPicture(node))throw new Error('挿入後の画像を確認できません。');
        if(!record.box||!Object.keys(check.box).every(key=>Math.abs(record.box[key]-check.box[key])<=.15)||
            !imageCrop(node).every((value,index)=>Math.abs(value-check.crop[index])<=1)){
          throw new Error('挿入後の画像の位置・寸法またはトリミングが一致しません。');
        }
      }
      if(check.cover)continue;
      const text=descendants(child(node,'txBody')||node,'t').map(n=>n.textContent).join('');
      if(text!==check.text)throw new Error('挿入後の文字が一致しません。');
      {
        const geom=descendants(child(node,'spPr'),'prstGeom')[0],gd=geom&&descendants(geom,'gd').find(n=>n.getAttribute('name')==='adj');
        if(geom?.getAttribute('prst')!=='roundRect'||gd?.getAttribute('fmla')!==`val ${check.value}`)throw new Error('角丸の反映を確認できません。');
      }
    }
  }
  async function apply(operation,{replace=false,status=()=>{},confirmReplace,confirmCopy}={}){
    if(!['round','cover'].includes(operation.kind))throw new Error('この操作は対応していません。');
    if(!Office.context.requirements.isSetSupported('PowerPointApi','1.8'))throw new Error('PowerPointApi 1.8以上が必要です。');
    return PowerPoint.run(async context=>{
      const selected=context.presentation.getSelectedShapes();selected.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height,items/zOrderPosition');await context.sync();
      if(operation.kind==='cover'){
        if(replace||selected.items.length!==1||selected.items[0].type!=='Image')throw new Error('スライドに埋め込まれた画像を1点だけ選択してください。');
        const page=context.presentation.pageSetup;page.load('slideWidth,slideHeight');await context.sync();
        operation={kind:'cover',width:page.slideWidth,height:page.slideHeight};
        if(confirmCopy&&!await confirmCopy())return {cancelled:true};
      }
      const targets=selected.items.filter(s=>s.type==='GeometricShape'||s.type==='Image');
      if(!targets.length)throw new Error('画像または四角形を選択してください。');
      const owners=targets.map(shape=>({shape,slide:shape.getParentSlide()}));owners.forEach(o=>o.slide.load('id'));await context.sync();
      const groups=new Map();for(const o of owners){if(!groups.has(o.slide.id))groups.set(o.slide.id,{slide:o.slide,targets:[]});
        const meta={};for(const key of ['id','name','type','left','top','width','height','zOrderPosition'])meta[key]=o.shape[key];groups.get(o.slide.id).targets.push(meta);
      }
      if(replace&&confirmReplace&&!await confirmReplace())return {cancelled:true};
      const prepared=[];let completed=0;
      // Preflight all target slides before any insertion or deletion.
      for(const group of groups.values()){
        status('変更済みスライドを準備中…');const result=group.slide.exportAsBase64();await context.sync();
        prepared.push({...group,...await transform(result.value,group.targets,operation)});
      }
      let count=0;
      try{for(const group of prepared){
        const slides=context.presentation.slides;slides.load('items/id');await context.sync();const before=new Set(slides.items.map(s=>s.id));
        context.presentation.insertSlidesFromBase64(group.base64,{targetSlideId:group.slide.id,formatting:'KeepSourceFormatting'});await context.sync();
        group.base64=null;
        slides.load('items/id');await context.sync();const added=slides.items.filter(s=>!before.has(s.id));
        if(added.length!==1)throw new Error('挿入結果を特定できません。元スライドは削除していません。追加されたスライドを確認してください。');
        try{const exported=added[0].exportAsBase64();await context.sync();await verify(exported.value,group.checks);}catch(e){throw new Error(`${e.message} 元スライドは残しています。追加コピーを確認してください。`);}
        if(replace){group.slide.delete();await context.sync();}
        context.presentation.setSelectedSlides([added[0].id]);await context.sync();completed++;
        count+=group.count;
      }}catch(error){if(completed)throw new Error(`${completed}スライドは処理済みです。${error.message}`);throw error;}
      const skipped=selected.items.length-targets.length+prepared.reduce((total,group)=>total+group.skipped,0);
      return {count,slides:completed,replace,skipped};
    });
  }
  root.FileStyleXml={transform,verify,apply};
})(window);
