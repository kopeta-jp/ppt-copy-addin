// Style Kit 2.5.2. Read the selected objects, then add one independent object per result.
(function(root){
  'use strict';
  const PT=72/25.4,MAX_PIXELS=4000000,MAX_SIDE=4096,MAX_SVG=900000;
  const pause=()=>new Promise(resolve=>setTimeout(resolve,0));
  const fmt=n=>String(Math.round(n*100)/100);
  const hex=v=>root.FileStyleCore.color(v);
  const fail=message=>{throw new Error(message);};
  const complexity='輪郭が複雑です。文字数や選択数を減らしてください。';

  // Exact separable squared Euclidean distance to foreground (expand) or background (inset).
  // Each scanline stores the lower envelope of parabolas, including subpixel edge coverage.
  function distance(field,w,h){
    const n=Math.max(w,h),sites=new Int32Array(n),edges=new Float64Array(n+1),row=new Float32Array(n);
    function pass(start,stride,size){
      for(let i=0;i<size;i++)row[i]=field[start+i*stride];
      let k=-1;
      for(let i=0;i<size;i++){
        if(!Number.isFinite(row[i]))continue;
        let hit=-Infinity;
        while(k>=0){
          const j=sites[k];
          hit=(row[i]+i*i-row[j]-j*j)/(2*(i-j));
          if(hit>edges[k])break;
          k--;
        }
        sites[++k]=i;edges[k]=k===0?-Infinity:hit;edges[k+1]=Infinity;
      }
      if(k<0)return;
      k=0;
      for(let i=0;i<size;i++){
        while(edges[k+1]<i)k++;
        const delta=i-sites[k];
        field[start+i*stride]=row[sites[k]]+delta*delta;
      }
    }
    for(let y=0;y<h;y++)pass(y*w,1,w);
    for(let x=0;x<w;x++)pass(x,w,h);
  }
  function offsetField(field,w,h,amount){
    if(!amount)return;
    const sign=Math.sign(amount),r=Math.abs(amount);
    // For fractions of a pixel, interpolate the original antialiased contour.
    const frac=r<1?field.slice():null;
    for(let i=0;i<field.length;i++){
      const a=field[i]*sign;
      field[i]=a>=0?Math.pow(.5-a,2):Infinity;
    }
    distance(field,w,h);
    for(let i=0;i<field.length;i++){
      const d=sign*(Math.max(r,1)+.5-Math.sqrt(field[i]));
      field[i]=frac?frac[i]*(1-r)+Math.max(-.5,Math.min(.5,d))*r:d;
    }
  }
  // Iterative Douglas-Peucker. Split a closed ring at a distant point before reducing it.
  function simplify(ring,tol){
    const last=ring.length-1,keep=new Uint8Array(ring.length);
    let pivot=0,far=0;
    for(let i=1;i<last;i++){
      const d=(ring[i][0]-ring[0][0])**2+(ring[i][1]-ring[0][1])**2;
      if(d>far){far=d;pivot=i;}
    }
    const stack=[0,pivot,pivot,last];keep[0]=keep[pivot]=1;
    while(stack.length){
      const end=stack.pop(),start=stack.pop();
      const [x,y]=ring[start],dx=ring[end][0]-x,dy=ring[end][1]-y,len=dx*dx+dy*dy;
      let max=tol*tol,at=-1;
      for(let i=start+1;i<end;i++){
        const u=ring[i][0]-x,v=ring[i][1]-y;
        const t=len?Math.max(0,Math.min(1,(u*dx+v*dy)/len)):0;
        const d=(u-dx*t)**2+(v-dy*t)**2;
        if(d>max){max=d;at=i;}
      }
      if(at!==-1){keep[at]=1;stack.push(start,at,at,end);}
    }
    return ring.filter((_,i)=>keep[i]);
  }
  // Marching squares. Intersections are keyed by the grid edge, not a rounded coordinate.
  function trace(f,w,h){
    const graph=new Map();
    function pair(a,b){
      const x=graph.get(a),y=graph.get(b);
      if(x)x.push(b);else graph.set(a,[b]);
      if(y)y.push(a);else graph.set(b,[a]);
      if(graph.size>140000)fail(complexity);
    }
    for(let y=0;y<h-1;y++){
      for(let i=y*w,end=i+w-1;i<end;i++){
        const a=f[i],b=f[i+1],c=f[i+w+1],d=f[i+w];
        const code=(a>0?1:0)|(b>0?2:0)|(c>0?4:0)|(d>0?8:0);
        if(!code||code===15)continue;
        const top=2*i,left=top+1,right=top+3,bottom=top+w*2;
        switch(code){
          case 1:case 14:pair(left,top);break;
          case 2:case 13:pair(top,right);break;
          case 3:case 12:pair(left,right);break;
          case 4:case 11:pair(right,bottom);break;
          case 6:case 9:pair(top,bottom);break;
          case 7:case 8:pair(left,bottom);break;
          default:
            if(a*c>b*d){pair(top,right);pair(bottom,left);}
            else{pair(top,left);pair(right,bottom);}
        }
      }
    }
    const paths=[];
    for(const start of graph.keys()){
      const ring=[];let prev=-1,node=start;
      do{
        const neighbors=graph.get(node);
        if(neighbors?.length!==2)fail('輪郭が途切れています。テキストボックスを広げてください。');
        const p=node>>1,vertical=node&1,z=f[p],t=z/(z-f[p+(vertical?w:1)]);
        ring.push([p%w+.5+(vertical?0:t),Math.floor(p/w)+.5+(vertical?t:0)]);
        graph.delete(node);
        const next=neighbors[0]===prev?neighbors[1]:neighbors[0];prev=node;node=next;
      }while(node!==start);
      ring.push(ring[0]);
      const vertices=simplify(ring,.32);
      if(vertices.length>=3)paths.push('M'+vertices.map(([x,y])=>fmt(x)+' '+fmt(y)).join(' ')+'Z');
    }
    if(!paths.length)fail('文字の輪郭が残りません。内側の距離を小さくしてください。');
    return paths.join('');
  }
  function svg(w,h,path,color,opacity=1){
    if(!hex(color)||!Number.isFinite(opacity)||!path)fail('輪郭の色を取得できません。');
    const data='<svg xmlns="http://www.w3.org/2000/svg" width="'+fmt(w)+'" height="'+fmt(h)+'" viewBox="0 0 '+fmt(w)+' '+fmt(h)+'"><path fill="'+hex(color)+'" fill-rule="evenodd" fill-opacity="'+opacity+'" d="'+path+'"/></svg>';
    if(data.length>MAX_SVG)fail(complexity);
    return data;
  }
  async function pngImage(png){
    if(!png||png.length>30000000)fail('描画データを取得できません。');
    const image=new Image();
    await new Promise((resolve,reject)=>{
      image.onload=resolve;image.onerror=()=>reject(new Error('描画した画像を読み取れません。'));
      image.src='data:image/png;base64,'+png.replace(/^data:image\/png;base64,/i,'').replace(/\s/g,'');
    });
    if(!image.naturalWidth||!image.naturalHeight)fail('空の画像が返されました。');
    return image;
  }
  function sampleImage(image,w,h){
    const canvas=document.createElement('canvas');
    canvas.width=w;canvas.height=h;
    const ctx=canvas.getContext('2d',{willReadFrequently:true});
    if(!ctx)fail('文字を描画できません。');
    try{
      ctx.drawImage(image,0,0,w,h);
      return ctx.getImageData(0,0,w,h).data;
    }finally{canvas.width=canvas.height=1;}
  }
  // At most one read-only slide render per command, only for a mismatched shape PNG.
  // The slide is a reference for placement. Only pixels from the selected shape are traced.
  function slideReference(context,slide){
    let task;
    async function read(){
      const page=context.presentation.pageSetup;
      if(!page||typeof slide.getImageAsBase64!=='function')return null;
      page.load('slideWidth,slideHeight');await context.sync();
      const pw=page.slideWidth,ph=page.slideHeight;
      if(!(pw>0&&ph>0))return null;
      const width=Math.max(1,Math.floor(Math.min(3072,3072*pw/ph,Math.sqrt(MAX_PIXELS*pw/ph))));
      const result=slide.getImageAsBase64({width});await context.sync();
      const image=await pngImage(result.value);
      const w=image.naturalWidth,h=image.naturalHeight;
      if(w*h>MAX_PIXELS+5000||Math.abs(h-w*ph/pw)>2)return null;
      return {pixels:sampleImage(image,w,h),w,h,xScale:w/pw,yScale:h/ph};
    }
    return ()=>task||(task=read().catch(()=>null));
  }
  function inkBounds(pixels,w,h,threshold){
    let left=w,top=h,right=0,bottom=0,count=0;
    for(let y=0,i=3;y<h;y++)for(let x=0;x<w;x++,i+=4){
      if(pixels[i]<=threshold)continue;
      left=Math.min(left,x);right=Math.max(right,x+1);
      top=Math.min(top,y);bottom=Math.max(bottom,y+1);count++;
    }
    return {left,top,width:right-left,height:bottom-top,count};
  }
  // Match the visible lettering, not the transparent edges of its image. Reject
  // same-color backgrounds or nearby graphics unless the actual glyphs match.
  function registerInk(ref,s,src,iw,bounds,rgb,threshold){
    if(!ref)return null;
    const {pixels,w,h,xScale:sx,yScale:sy}=ref;
    const x0=Math.max(0,Math.floor(s.left*sx)),x1=Math.min(w,Math.ceil((s.left+s.width)*sx));
    const y0=Math.max(0,Math.floor(s.top*sy)),y1=Math.min(h,Math.ceil((s.top+s.height)*sy));
    if(x0>=x1||y0>=y1)return null;
    const near=(x,y,t)=>{
      if(x<0||y<0||x>=w||y>=h)return false;
      const i=(y*w+x)*4;
      return pixels[i+3]>127&&Math.max(Math.abs(pixels[i]-rgb[0]),Math.abs(pixels[i+1]-rgb[1]),Math.abs(pixels[i+2]-rgb[2]))<=t;
    };
    let l=x1,r=x0,t=y1,b=y0,count=0;
    for(let y=y0;y<y1;y++)for(let x=x0;x<x1;x++){
      if(!near(x,y,24))continue;
      l=Math.min(l,x);r=Math.max(r,x+1);t=Math.min(t,y);b=Math.max(b,y+1);count++;
    }
    if(count<12||count>(x1-x0)*(y1-y0)*.88)return null;
    const dw=r-l,dh=b-t;
    // Use the longer span for scale. A single factor keeps circles round and
    // offsets in physical units, even when padding is unequal on the two axes.
    const scale=dw>=dh?bounds.width*sx/dw:bounds.height*sy/dh;
    const a=sx/scale,c=sy/scale;
    if(Math.abs(bounds.width*a-dw)>Math.max(3,dw*.05)||
       Math.abs(bounds.height*c-dh)>Math.max(3,dh*.05))return null;
    const cx=bounds.left+bounds.width/2,cy=bounds.top+bounds.height/2;
    const baseX=(l+r)/2-cx*a,baseY=(t+b)/2-cy*c;
    const step=Math.max(1,Math.floor(Math.sqrt(bounds.width*bounds.height/5000)));
    let hits=0,ink=0,bg=0,extra=0;
    for(let y=bounds.top;y<bounds.top+bounds.height;y+=step){
      for(let x=bounds.left;x<bounds.left+bounds.width;x+=step){
        const match=near(Math.floor(baseX+(x+.5)*a),Math.floor(baseY+(y+.5)*c),64);
        if(src[(y*iw+x)*4+3]>threshold){ink++;if(match)hits++;}
        else{bg++;if(match)extra++;}
      }
    }
    if(ink<8||hits<.7*ink||extra>.25*bg)return null;
    return {scale,left:baseX/sx,top:baseY/sy};
  }
  async function placement(s,iw,ih,pixels,rgb,alpha,reference){
    const scale=s.width>=s.height?iw/s.width:ih/s.height;
    const centered=k=>({scale:k,left:s.left+(s.width-iw/k)/2,top:s.top+(s.height-ih/k)/2});
    if(Math.max(Math.abs(iw-s.width*scale),Math.abs(ih-s.height*scale))<=2)return centered(scale);
    const bounds=inkBounds(pixels,iw,ih,alpha/2);
    if(!bounds.count)fail('表示されている文字がありません。');
    const match=registerInk(await reference(),s,pixels,iw,bounds,rgb,alpha/2);
    if(match)return match;
    // Never stretch one axis to fit. Fit the ink in the frame and keep the
    // original visible when the slide cannot give a reliable registration.
    const k=Math.max(scale,bounds.width/s.width,bounds.height/s.height);
    const fallback=centered(k);
    for(const axis of ['left','top']){
      const size=axis==='left'?'width':'height';
      const start=s[axis]-bounds[axis]/k;
      const end=start+s[size]-bounds[size]/k;
      fallback[axis]=Math.max(start,Math.min(end,fallback[axis]));
    }
    return {...fallback,estimated:true};
  }

  async function textPath(png,s,offset,color,reference){
    const image=await pngImage(png);
    const rawW=image.naturalWidth,rawH=image.naturalHeight;
    const limit=(w,h)=>Math.min(1,(MAX_SIDE-12)/Math.max(w,h),Math.sqrt((MAX_PIXELS-100000)/(w*h)));
    const cap=limit(rawW,rawH);
    let iw=Math.max(1,Math.floor(rawW*cap)),ih=Math.max(1,Math.floor(rawH*cap));
    let pixels=sampleImage(image,iw,ih);
    let maxAlpha=0,ink=0,dominant=0;
    for(let i=3;i<pixels.length;i+=4)if(pixels[i]>maxAlpha){maxAlpha=pixels[i];dominant=i-3;}
    if(maxAlpha<10)fail('表示されている文字がありません。');
    const rgb=[pixels[dominant],pixels[dominant+1],pixels[dominant+2]];

    const pos=await placement(s,iw,ih,pixels,rgb,maxAlpha,reference);
    let scale=pos.scale;
    const extra=2*Math.max(0,offset)*scale,shrink=limit(iw+extra,ih+extra);
    if(shrink<1){
      iw=Math.max(1,Math.round(iw*shrink));ih=Math.max(1,Math.round(ih*shrink));
      scale*=shrink;
      pixels=sampleImage(image,iw,ih);
    }
    const pad=3+Math.ceil(Math.max(0,offset)*scale);
    const w=iw+2*pad,h=ih+2*pad;
    if(w*h>MAX_PIXELS||Math.max(w,h)>MAX_SIDE)fail('文字画像が大きすぎます。範囲かオフセットを小さくしてください。');
    const field=new Float32Array(w*h);field.fill(-.5);
    let colored=0;
    for(let y=0,i=0;y<ih;y++){
      for(let x=0;x<iw;x++,i+=4){
        const a=pixels[i+3]/maxAlpha;
        field[(y+pad)*w+x+pad]=a-.5;
        if(a>.5){
          ink++;
          if(a>.94&&(Math.abs(pixels[i]-rgb[0])+Math.abs(pixels[i+1]-rgb[1])+Math.abs(pixels[i+2]-rgb[2])>38))colored++;
        }
      }
    }
    if(!ink||ink>iw*ih*.93)fail('透明な背景の文字を選択してください。');
    if(!color&&colored>ink*.01)fail('文字のアウトラインには単色の文字を選択してください。');
    if(!color)color='#'+rgb.map(v=>v.toString(16).padStart(2,'0')).join('');
    await pause();
    offsetField(field,w,h,offset*scale);
    await pause();
    const path=trace(field,w,h);
    return {svg:svg(w,h,path,color,offset?1:Math.round(maxAlpha/255*1000)/1000),
      box:{left:pos.left-pad/scale,top:pos.top-pad/scale,width:w/scale,height:h/scale},
      rotation:0,text:true,estimated:!!pos.estimated};
  }

  function centered(s,width,height){
    return {left:s.left+(s.width-width)/2,top:s.top+(s.height-height)/2,width,height};
  }
  function roundedRing(w,h,r,t,join){
    function loop(x,y,W,H,R,bevel=false){
      if(W<=0||H<=0)return '';
      const a=Math.min(W/2,H/2,R),right=x+W,bottom=y+H;
      const corner=(X,Y)=>(bevel||!a?'L':'A'+fmt(a)+' '+fmt(a)+' 0 0 1 ')+fmt(X)+' '+fmt(Y);
      return 'M'+fmt(x+a)+' '+fmt(y)+'H'+fmt(right-a)+corner(right,y+a)+'V'+fmt(bottom-a)+
        corner(right-a,bottom)+'H'+fmt(x+a)+corner(x,bottom-a)+'V'+fmt(y+a)+corner(x+a,y)+'Z';
    }
    return loop(0,0,w,h,r,join==='bevel')+loop(t,t,w-2*t,h-2*t,Math.max(0,r-t));
  }
  function shapePlan(s,g,offset,color){
    const {width:w,height:h,rotation}=s,short=Math.min(w,h);
    const rect=g.preset==='rect',round=g.preset==='roundRect';
    const circle=g.preset==='ellipse'&&Math.abs(w-h)<.02;
    const line=s.type==='Line'&&['line','straightConnector1','lineInv'].includes(g.preset);
    if(s.type==='Line'&&!line||(!line&&!rect&&!round&&!circle))return null;
    if((!line&&short<=0)||(round&&!Number.isFinite(g.ratio)))return null;
    const radius=round?short*g.ratio:0;
    if(offset){
      if(line)return null;
      if(short+2*offset<.1)fail('内側の距離が大きすぎます。小さくしてください。');
      const box=centered(s,w+2*offset,h+2*offset);
      const r=round?Math.max(0,radius+offset):0;
      return {box,rotation,color,kind:circle?'Ellipse':r?'RoundRectangle':'Rectangle',ratio:r/Math.min(box.width,box.height)};
    }
    const stroke=s.lineFormat,t=stroke.weight;
    if(!stroke.visible||!Number.isFinite(t)||t<=0||stroke.dashStyle!=='Solid'||stroke.style!=='Single'||
       !hex(stroke.color)||g.arrows||g.inset||stroke.transparency===1)return null;
    const paint={color:hex(stroke.color),transparency:stroke.transparency||0};
    if(line){
      const length=Math.hypot(w,h);
      if(!length)return null;
      const angle=Math.atan2(h,w)*180/Math.PI*(g.flip!==(g.preset==='lineInv')?-1:1);
      const cap=g.cap==='rnd',box=centered(s,length+((cap||g.cap==='sq')?t:0),t);
      return {...paint,kind:cap?'RoundRectangle':'Rectangle',box,rotation:rotation+angle,ratio:cap ? .5 : 0};
    }
    const box=centered(s,w+t,h+t);
    if(round||rect&&['round','bevel'].includes(g.join)){
      const path=roundedRing(box.width,box.height,radius+t/2,t,g.join);
      return {box,rotation,svg:svg(box.width,box.height,path,paint.color,1-paint.transparency)};
    }
    const solid=t>=short;
    return {...paint,box,rotation,kind:circle?(solid?'Ellipse':'Donut'):(solid?'Rectangle':'Frame'),
      ratio:solid?0:t/(short+t)};
  }

  const keys=['id','name','type','left','top','width','height','rotation','zOrderPosition'];
  const props=keys.map(k=>'items/'+k).join(',');
  const fingerprint=s=>Object.fromEntries(keys.map(k=>[k,s[k]]));
  // PowerPoint may expose both an object selection and its entire text, or only
  // a range during text editing. Always resolve and then recheck the same shape IDs.
  async function pathSelection(context,full){
    const p=context.presentation,slides=p.getSelectedSlides(),selected=p.getSelectedShapes();
    const range=p.getSelectedTextRangeOrNullObject();
    range.load('text,start');slides.load('items/id');selected.load(full?props:'items/id');
    await context.sync();
    if(slides.items.length!==1)fail('スライドを1枚だけ選択してください。');
    const items=selected.items.slice();
    let selection=null;
    if(!range.isNullObject&&items.length<=1){
      // In caret-only mode the host may return an empty range with a valid parent.
      if(!items.length){
        const parent=range.getParentTextFrame().getParentShape();
        parent.load(full?keys.join(','):'id');await context.sync();
        items.push(parent);
      }
      selection={text:range.text||'',start:range.start};
    }
    return {slide:slides.items[0],items,selection};
  }
  function normalizeText(value){
    // CR, LF and manual line breaks vary by host. Exclude only the terminal paragraph mark.
    return value.replace(/\r\n?|\v/g,'\n').replace(/\n$/,'');
  }
  function isPartial(range,whole){
    return !!range?.text&&(range.start>0||normalizeText(range.text)!==normalizeText(whole));
  }
  async function prepare({mode,mm,color,readGeometry,status,confirmWhole}){
    const offset=mode==='offset'?mm*PT:0;
    if(mode==='offset'&&(!root.FileStyleCore.offset(mm)||!hex(color)))fail('距離と色を確認してください。');
    return PowerPoint.run(async context=>{
      const {slide,items,selection}=await pathSelection(context,true);
      if(!items.length)fail('テキストボックスまたは図形を選択してください。');
      if(items.length>40)fail('一度に40個まで選択してください。');
      const textItems=[],objects=[],frames=new Map(),plans=[];
      for(const s of items){
        if(![s.width,s.height,s.left,s.top,s.rotation,s.zOrderPosition].every(Number.isFinite))fail('位置を確認できません。');
        if(['TextBox','GeometricShape','Placeholder'].includes(s.type)){
          const frame=s.getTextFrameOrNullObject();frame.load('hasText');frames.set(s,frame);
          s.fill.load('type');s.lineFormat.load('visible');
        }
      }
      await context.sync();
      for(const s of items){
        const f=frames.get(s),hasText=f&&!f.isNullObject&&f.hasText;
        if(hasText&&s.fill.type==='NoFill'&&s.lineFormat.visible===false){
          if(Math.abs(s.rotation)>.001)fail('回転を解除してから文字を選択してください。');
          if(s.width<=0||s.height<=0)fail('文字の幅と高さを確認してください。');
          const text=f.textRange;text.load('text');textItems.push({s,text});
        }else if(s.type==='GeometricShape'||s.type==='Line'&&!offset){
          if(!offset)s.lineFormat.load('visible,weight,color,transparency,dashStyle,style');
          objects.push(s);
        }else if(hasText)fail('文字の輪郭を取るには、テキストボックスの塗りと枠線をなしにしてください。');
      }
      if(textItems.length>10)fail('文字は一度に10個まで選択してください。');
      if(textItems.length)await context.sync();
      if(textItems.length===1&&isPartial(selection,textItems[0].text.text)){
        if(!await confirmWhole())return {cancelled:true};
      }
      if(objects.length){
        const geometry=await readGeometry(context,objects);
        for(const s of objects){
          const g=geometry.get(s);
          const plan=shapePlan(s,g,offset,color);
          if(plan)plans.push({...plan,source:fingerprint(s)});
        }
      }
      const reference=slideReference(context,slide);
      for(const [i,{s,text}] of textItems.entries()){
        status('文字の輪郭を取得中… '+(i+1)+' / '+textItems.length);
        const extra=2*Math.max(0,offset),w=s.width+extra,h=s.height+extra;
        const scale=Math.min(8,(MAX_SIDE-12)/Math.max(w,h),Math.sqrt((MAX_PIXELS-100000)/(w*h)));
        if(scale<1||offset&&Math.abs(offset)*scale<.45)fail('この文字サイズでは距離を正確に表現できません。ボックスを小さくするか距離を広げてください。');
        const result=s.getImageAsBase64({width:Math.max(1,Math.floor(s.width*scale))});
        await context.sync();
        const plan=await textPath(result.value,s,offset,offset?color:null,reference);
        // Only compare text in memory during this operation. It is never included in the SVG or settings.
        plans.push({...plan,source:fingerprint(s),originalText:text.text});
      }
      if(!plans.length)fail(offset?'透明なテキストボックス、四角形、角丸四角形、正円を選択してください。':'文字、矢印のない直線、四角形または正円の実線を選択してください。');
      // Work from front to back so the intended insertion point remains next to each source.
      plans.sort((a,b)=>b.source.zOrderPosition-a.source.zOrderPosition);
      return {id:slide.id,selection,selected:items.map(s=>s.id),plans,skipped:items.length-plans.length};
    });
  }
  function loadSource(shape,plan){
    shape.load(keys.join(','));
    if(!plan.text)return null;
    const range=shape.textFrame.textRange;
    range.load('text');return range;
  }
  function checkSource(shape,plan,range){
    if(!shape||keys.some(k=>k!=='zOrderPosition'&&shape[k]!==plan.source[k]))fail('選択した図形が変わりました。再選択してください。');
    if(plan.text&&range.text!==plan.originalText)fail('処理中に文字が変わったため停止しました。元の文字は残しています。');
  }
  async function active(context,batch,first){
    if(first){
      const {slide,items,selection}=await pathSelection(context,false);
      if(slide.id!==batch.id)fail('スライドが切り替わったため停止しました。');
      if(items.length!==batch.selected.length||items.some(s=>!batch.selected.includes(s.id)))
        fail('選択が変わったため停止しました。');
      const plan=batch.plans[0];
      if(plan.text&&isPartial(selection,plan.originalText)&&
        (selection.start!==batch.selection?.start||selection.text!==batch.selection?.text))
        fail('選択した文字が変わったため停止しました。');
      return slide;
    }
    const slides=context.presentation.getSelectedSlides();
    slides.load('items/id');await context.sync();
    if(slides.items.length!==1||slides.items[0].id!==batch.id)fail('スライドが切り替わったため停止しました。');
    return slides.items[0];
  }
  let downloadUrl=null;
  function offerDownload(link,svg){
    if(downloadUrl)URL.revokeObjectURL(downloadUrl);
    downloadUrl=null;link.hidden=!svg;link.removeAttribute('href');
    if(svg){
      downloadUrl=URL.createObjectURL(new Blob([svg],{type:'image/svg+xml'}));
      link.href=downloadUrl;link.download='Style-Kit-path.svg';
    }
  }
  async function insertSvg(plan,batch,first,download){
    const doc=Office.context.document;
    const {left,top,width,height}=plan.box;
    const options={coercionType:Office.CoercionType?.XmlSvg,imageLeft:Math.max(0,left),imageTop:Math.max(0,top),imageWidth:width,imageHeight:height};
    if(!options.coercionType||!Office.context.requirements.isSetSupported('ImageCoercion','1.2')){
      offerDownload(download,plan.svg);fail('SVGを直接挿入できません。SVGを保存して挿入してください。');
    }
    const before=await PowerPoint.run(async context=>{
      const slide=await active(context,batch,first),all=slide.shapes,src=all.getItem(plan.source.id);
      const range=loadSource(src,plan);all.load('items/id');await context.sync();checkSource(src,plan,range);
      // Clear object selection before the Common API write to avoid replacing an existing object.
      slide.setSelectedShapes([]);await context.sync();
      return all.items.map(s=>s.id);
    });
    const ids=new Set(before);
    const write=body=>new Promise(resolve=>doc.setSelectedDataAsync(body,options,result=>resolve(result)));
    const find=()=>PowerPoint.run(async context=>{
      const slide=await active(context,batch,false),all=slide.shapes;
      all.load('items/id,items/type');await context.sync();
      const added=all.items.filter(s=>!ids.has(s.id));
      if(all.items.length!==ids.size+added.length||added.length>1||added.some(s=>!['Graphic','Image'].includes(s.type)))
        fail('挿入結果を特定できません。スライドを確認してください。');
      return added[0]?.id;
    });
    try{
      let result=await write(plan.svg),id=await find();
      // Hosts differ in SVG encoding support. Only retry a rejected write with no new object.
      if(!id&&result.status===Office.AsyncResultStatus.Failed){
        result=await write(btoa(plan.svg));id=await find();
      }
      if(!id)fail('SVGを挿入できません。保存して挿入してください。');
      return id;
    }catch(e){offerDownload(download,plan.svg);throw e;}
  }

  const defaults={RoundRectangle:.16667,Frame:.125,Donut:.25};
  async function place(plan,id,batch,first,behind){
    return PowerPoint.run(async context=>{
      const slide=await active(context,batch,first),source=slide.shapes.getItem(plan.source.id);
      const range=loadSource(source,plan);await context.sync();
      checkSource(source,plan,range);
      const shape=id?slide.shapes.getItem(id):slide.shapes.addGeometricShape(plan.kind,plan.box);
      if(!id){
        shape.fill.setSolidColor(plan.color);
        if(plan.transparency)shape.fill.transparency=plan.transparency;
        shape.lineFormat.visible=false;
      }else{
        // Some hosts constrain the initial position or scale of an inserted SVG.
        shape.width=plan.box.width;shape.height=plan.box.height;
        shape.left=plan.box.left;shape.top=plan.box.top;
      }
      if(plan.rotation)shape.rotation=(plan.rotation%360+360)%360;
      shape.name=(behind?'オフセット ':plan.text?'文字パス ':'パス ')+plan.source.id;
      const adjustment=plan.ratio?shape.adjustments.get(0):null;
      shape.load('id,width,height,left,top,zOrderPosition');await context.sync();
      if(adjustment){
        // Calibrate against the new preset's actual default (hosts use different adjustment units).
        const scale=adjustment.value/defaults[plan.kind];
        if(!Number.isFinite(scale)||scale<=0)fail('図形の調整値を取得できません。');
        shape.adjustments.set(0,Math.min(.5,plan.ratio)*scale);
      }
      if(Object.keys(plan.box).some(k=>Math.abs(shape[k]-plan.box[k])>.25))fail('追加した図形のサイズまたは位置が一致しません。元の図形は残しています。');
      const from=shape.zOrderPosition,to=source.zOrderPosition-(from<source.zOrderPosition?1:0)+(behind?0:1);
      if(Math.min(Math.abs(to-from),to+1)>240)fail('重なり順が複雑です。追加した図形の位置を手動で調整してください。');
      if(to+1<Math.abs(to-from)){
        shape.setZOrder('SendToBack');
        for(let i=0;i<to;i++)shape.setZOrder('BringForward');
      }else{
        for(let i=0;i<Math.abs(to-from);i++)shape.setZOrder(to<from?'SendBackward':'BringForward');
      }
      shape.load('zOrderPosition');source.load('zOrderPosition');await context.sync();
      if(shape.zOrderPosition!==source.zOrderPosition+(behind?-1:1))fail('追加したパスの重なり順を確認してください。元は残しています。');
      return shape.id;
    });
  }
  async function finish(batch,ids,hide){
    return PowerPoint.run(async context=>{
      const slide=await active(context,batch,false);
      const pairs=batch.plans.map((plan,i)=>{
        const source=slide.shapes.getItem(plan.source.id),added=slide.shapes.getItem(ids[i]);
        const range=loadSource(source,plan);added.load('id,visible');return {source,added,plan,range};
      });
      await context.sync();
      for(const {source,added,plan,range} of pairs){
        checkSource(source,plan,range);
        if(!added.visible||batch.selected.includes(added.id))fail('パスを確認できません。元の文字・線は残しています。');
      }
      if(hide){
        for(const {source,plan} of pairs){
          if(plan.estimated)continue;
          if(plan.text||plan.source.type==='Line')source.visible=false;
          else source.lineFormat.visible=false;
        }
        await context.sync();
      }
      slide.setSelectedShapes(ids);await context.sync();
    });
  }
  async function run(options){
    const {mode,status,download}=options;
    if(!['offset','outline'].includes(mode))fail('操作を選択してください。');
    if(!Office.context.requirements.isSetSupported('PowerPointApi','1.10'))fail('パスの操作にはPowerPointApi 1.10以上が必要です。');
    offerDownload(download,null);
    const batch=await prepare(options),ids=[];
    if(batch.cancelled)return batch;
    const behind=mode==='offset'&&options.mm>0;
    const svg=batch.plans.filter(p=>p.svg).length;
    try{
      for(const [i,plan] of batch.plans.entries()){
        status('パスを追加中… '+(i+1)+' / '+batch.plans.length);
        const next=plan.svg?await insertSvg(plan,batch,i===0,download):null;
        ids.push(await place(plan,next,batch,i===0&&!next,behind));
      }
      await finish(batch,ids,mode==='outline'&&options.hide);
    }catch(e){
      const msg=e?.message||'パスを追加できませんでした。';
      fail((ids.length?ids.length+'件を追加後に停止。':'')+msg);
    }
    const estimated=batch.plans.filter(p=>p.estimated).length;
    const warning=estimated?estimated+'件は位置を推定しました。該当する元の文字は残しています。':'';
    return {count:ids.length,skipped:batch.skipped,svg,warning};
  }
  root.FileStylePaths={run};
})(window);
