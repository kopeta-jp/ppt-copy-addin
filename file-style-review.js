(function(root){
  'use strict';
  const C=root.FileStyleCore;
  const $=id=>document.getElementById(id);
  const mm=pt=>(pt*25.4/72).toFixed(2)+' mm';
  const labels={font:'フォント',size:'文字サイズ',color:'文字色',fill:'塗り',line:'線',position:'位置',dimension:'寸法',outside:'スライド外'};
  const axisLabel={left:'左位置',top:'上位置',width:'横幅',height:'縦幅'};
  const fields={font:'name',size:'size',color:'color'};
  const isColor=type=>['color','fill','line'].includes(type);
  const shapeTypes=['GeometricShape','TextBox','Callout','Freeform'];
  const near=(a,b)=>Math.abs(a-b)<.05;
  function paletteValues(palette,type){
    const font=type==='font',size=type==='size';
    const prop=font?'name':size?'size':'color';
    const values=palette[font?'fonts':size?'sizes':'colors'].map(item=>item.value);
    return [...new Set(values.concat(palette.textStyles.map(item=>item[prop])))];
  }
  function describe(type,value){return type==='size'?value+' pt':String(value);}
  function classify(all,palette){
    const defaults={};
    for(const type of ['font','size','color']){
      const vals=paletteValues(palette,type);
      const tally=new Map();
      for(const entry of all)if((isColor(entry.type)?'color':entry.type)===type){
        const value=String(entry.value).toLowerCase();
        tally.set(value,(tally.get(value)||0)+1);
      }
      defaults[type]={values:new Set(vals.map(x=>String(x).toLowerCase())),count:tally};
    }
    const issues=[];
    for(const entry of all){
      if(entry.done)continue;
      const type=isColor(entry.type)?'color':entry.type;
      if(defaults[type]){
        const {values,count}=defaults[type];
        const key=String(entry.value).toLowerCase();
        if(values.size&&values.has(key))continue;
        if(!values.size&&count.size<2)continue;
        entry.reason=values.size?'未登録':'使用中';
      }
      issues.push(entry);
    }
    return issues.sort((a,b)=>a.slideNumber-b.slideNumber||a.order-b.order||(a.start||0)-(b.start||0));
  }
  // Look for a repeated frame on at least two OTHER slides. Never infer intent from one pair.
  function compareLayout(boxes,issues){
    const axisNames=Object.keys(axisLabel);
    const buckets=new Map();
    for(const b of boxes){
      if(b.rotated||b.outside)continue;
      const indices=axisNames.map(k=>Math.floor(b[k]/6));
      const prefix=b.kind+'|';
      for(const axis of axisNames){
        const dim=axis==='width'||axis==='height';
        if(dim&&b.kind!=='GeometricShape')continue;
        const keyFor=idx=>prefix+axis+'|'+idx.join(',');
        const key=keyFor(indices);
        let current=buckets.get(key);
        if(!current){current=[];buckets.set(key,current);}
        current.push(b);
      }
    }
    for(const b of boxes){
      if(b.rotated||b.outside)continue;
      for(const axis of axisNames){
        const dim=axis==='width'||axis==='height';
        if(dim&&b.kind!=='GeometricShape')continue;
        // All three unaffected coordinates must agree to 0.05 pt.
        const round=axisNames.map(k=>Math.floor(b[k]/6));
        const candidates=new Map();
        const variations=axisNames.map((k,i)=>{
          const n=round[i],delta=k===axis?5:.05;
          return [...new Set([n,Math.floor((b[k]-delta)/6),Math.floor((b[k]+delta)/6)])];
        });
        for(const a of variations[0])for(const y of variations[1])for(const w of variations[2])for(const h of variations[3]){
          const group=buckets.get(b.kind+'|'+axis+'|'+[a,y,w,h].join(','));
          if(!group)continue;
          for(const p of group){
            if(p.slideId===b.slideId||Math.abs(p[axis]-b[axis])>5||!axisNames.every(k=>k===axis||near(p[k],b[k])))continue;
            const key=Math.round(p[axis]*20);
            if(!candidates.has(key))candidates.set(key,{value:p[axis],ids:new Set()});
            candidates.get(key).ids.add(p.slideId);
          }
        }
        const sorted=[...candidates.values()].sort((a,c)=>c.ids.size-a.ids.size);
        const best=sorted[0];
        if(!best||best.ids.size<2||best.ids.size<=(sorted[1]?.ids.size||0)||Math.abs(best.value-b[axis])<.15)continue;
        if([...candidates.values()].some(c=>near(c.value,b[axis])))continue;
        issues.push({...b,type:dim?'dimension':'position',axis,value:axisLabel[axis]+' '+mm(b[axis]),suggest:best.value,reason:best.ids.size+'枚と差'});
      }
    }
  }
  function create({status,action,getPalette,register}){
    let all=[],groups=[],group=null,index=-1,enabled=false,scanning=false,cancelled=false,scanned=false,fixes=[];
    const hit=()=>group?.entries[index];
    function controls(allowed=enabled){
      enabled=allowed;
      $('review-scan').disabled=!enabled;
      $('review-prev').disabled=!enabled||index<=0;
      $('review-next').disabled=!enabled||!group||index<0||index>=group.entries.length-1;
      $('review-apply').disabled=!enabled||!fixes.length||!hit()||hit().done;
      if(scanning){$('audit-cancel').hidden=false;$('audit-cancel').disabled=cancelled;}
    }
    function reset(){
      all=[];groups=[];group=null;index=-1;scanned=false;fixes=[];
      $('review-list').replaceChildren();$('review-colors').replaceChildren();
      $('review-results').hidden=true;$('review-detail').hidden=true;
      $('review-summary').textContent='';$('review-excluded').textContent='';
    }
    function check(){if(cancelled)throw new Error('チェックを中止しました。');}
    function collectText(meta,text,font,start=0,mixedCell=false){
      if(!text.trim())return;
      for(const type of Object.keys(fields)){
        const value=type==='color'?C.color(font?.color):font?.[fields[type]];
        if(!value)continue;
        all.push({...meta,type,value,start,length:text.length,text,mixedCell});
      }
    }
    async function readText(context,meta,range,excluded){
      const full=range.text;
      if(!full.trim())return;
      let queue=[{start:0,length:full.length,range}];
      const parts=[];
      while(queue.length){
        check();
        const batch=queue.splice(0,128);
        if(!batch[0].range){
          for(const p of batch){
            p.range=range.getSubstring(p.start,p.length);
            p.range.font.load('color,name,size');
          }
          await context.sync();
        }
        for(const part of batch){
          const {start,length}=part,f=part.range.font;
          const text=full.slice(start,start+length);
          if(!text.trim()&&length===1)continue;
          if(f.name&&f.size&&f.color){parts.push({start,text,font:{name:f.name,size:f.size,color:f.color}});continue;}
          let half=Math.floor(length/2);
          const code=full.charCodeAt(start+half);
          if(code>=0xdc00&&code<=0xdfff)half+=half+1<length?1:-1;
          if(half<=0){
            if(text.trim())excluded.add('一部の文字書式');
            parts.push({start,text,font:{name:f.name,size:f.size,color:f.color}});continue;
          }
          queue.push({start,length:half},{start:start+half,length:length-half});
        }
      }
      // Adjacent equal properties count as one hit even when other attributes change.
      for(const [type,property] of Object.entries(fields)){
        let prev;
        for(const p of parts.sort((a,b)=>a.start-b.start)){
          const value=type==='color'?C.color(p.font.color):p.font[property];
          if(!value||!p.text.trim())continue;
          if(prev&&prev.value===value&&prev.start+prev.length===p.start){
            prev.length+=p.text.length;prev.text+=p.text;
          }else{
            prev={...meta,type,value,start:p.start,length:p.text.length,text:p.text};
            all.push(prev);
          }
        }
      }
    }
    async function readTable(context,table,meta,excluded){
      const count=table.rowCount*table.columnCount;
      for(let i=0;i<count;i+=96){
        check();const cells=[];
        for(let j=i;j<Math.min(count,i+96);j++){
          const row=Math.floor(j/table.columnCount),col=j%table.columnCount;
          const cell=table.getCellOrNullObject(row,col);
          cell.load('text');cells.push({cell,row,col});
        }
        await context.sync();
        const valid=cells.filter(({cell})=>!cell.isNullObject&&cell.text.trim());
        for(const {cell} of valid)cell.font.load('name,size,color');
        if(valid.length)await context.sync();
        const mixed=valid.filter(({cell:c})=>!c.font.name||!c.font.size||!c.font.color);
        for(const {cell} of mixed)cell.load('textRuns');
        if(mixed.length)await context.sync();
        for(const entry of valid){
          const {cell,row,col}=entry,info={...meta,row,col};
          if(!mixed.includes(entry))collectText(info,cell.text,cell.font);
          else{
            let start=0;
            for(const run of cell.textRuns||[]){
              const text=run.text||'';collectText(info,text,run.font,start,true);start+=text.length;
            }
            excluded.add('混在セルの個別修正');
          }
        }
      }
    }
    async function scan(){
      reset();scanning=true;cancelled=false;controls(false);
      const boxes=[],excluded=new Set();
      try{
        const ids=await PowerPoint.run(async context=>{
          const slides=context.presentation.slides,selected=context.presentation.getSelectedSlides();
          slides.load('items/id');selected.load('items/id');await context.sync();
          const current=$('audit-scope').value==='current';
          if(current&&selected.items.length!==1)throw new Error('スライドを1枚選択してください。');
          return slides.items.map((s,i)=>({id:s.id,number:i+1})).filter(s=>!current||s.id===selected.items[0].id);
        });
        // A fresh request context per slide releases Office proxies as the scan advances.
        for(let i=0;i<ids.length;i++){
          check();status('資料を確認中　'+(i+1)+' / '+ids.length+' 枚');
          const source=ids[i];
          await PowerPoint.run(async context=>{
            const pres=context.presentation,slide=pres.slides.getItem(source.id);
            const page=Office.context.requirements.isSetSupported('PowerPointApi','1.10')?pres.pageSetup:null;
            if(page)page.load('slideWidth,slideHeight');else excluded.add('スライド外');
            slide.shapes.load('items/id,items/name,items/type,items/width,items/height,items/left,items/top'+(page?',items/rotation':''));
            await context.sync();
            const items=slide.shapes.items;
            for(let j=0;j<items.length;j+=100){
              check();const batch=[];
              for(let k=j;k<Math.min(j+100,items.length);k++){
                const shape=items[k],kind=shape.type;
                const {width,height,left,top}=shape;
                const meta={slideId:source.id,slideNumber:source.number,shapeId:shape.id,order:k,kind,name:shape.name||kind};
                if(page&&[left,top,width,height].every(Number.isFinite)&&width>=0&&height>=0){
                  const box={...meta,width,height,left,top,rotated:!!(shape.rotation%360)};
                  if(page&&!box.rotated&&(left<-.1||top<-.1||left+width>page.slideWidth+.1||top+height>page.slideHeight+.1)){
                    box.outside=true;
                    all.push({...box,type:'outside',value:'スライド外',reason:'はみ出し',pw:page.slideWidth,ph:page.slideHeight});
                  }
                  if(box.rotated)excluded.add('回転図形の配置');
                  if(['TextBox','GeometricShape','Image','Placeholder'].includes(kind))boxes.push(box);
                }
                if(['Group','Chart','SmartArt'].includes(kind)){excluded.add(kind+' 内');continue;}
                const record={meta};
                if(kind==='Table'){
                  if(!Office.context.requirements.isSetSupported('PowerPointApi','1.9')){excluded.add('表');continue;}
                  record.table=shape.getTable();record.table.load('rowCount,columnCount');
                }else{
                  if(shapeTypes.includes(kind)){
                    record.fill=shape.fill;record.fill.load('type,foregroundColor');
                  }
                  if([...shapeTypes,'Image','Line'].includes(kind)){
                    record.line=shape.lineFormat;record.line.load('visible,color');
                  }
                  if(kind!=='Image'&&kind!=='Line'){
                    record.frame=shape.getTextFrameOrNullObject();record.frame.load('hasText');
                  }
                }
                batch.push(record);
              }
              await context.sync();check();
              for(const o of batch){
                if(o.fill?.type==='Solid'&&C.color(o.fill.foregroundColor))all.push({...o.meta,type:'fill',value:C.color(o.fill.foregroundColor)});
                if(o.line?.visible&&C.color(o.line.color))all.push({...o.meta,type:'line',value:C.color(o.line.color)});
                if(o.frame&&!o.frame.isNullObject&&o.frame.hasText){
                  o.range=o.frame.textRange;o.range.load('text');o.range.font.load('color,name,size');
                }
              }
              await context.sync();
              for(const o of batch){
                check();
                if(o.range)await readText(context,o.meta,o.range,excluded);
                if(o.table)await readTable(context,o.table,o.meta,excluded);
              }
            }
          });
        }
        check();compareLayout(boxes,all);
        scanned=true;$('review-filter').value='';
        $('review-excluded').textContent=excluded.size?'対象外　'+[...excluded].join('・'):'';
        $('review-results').hidden=false;
        update();status(ids.length+'枚を確認しました。','success');
      }catch(e){
        reset();if(cancelled)status('チェックを中止しました。','success');else throw e;
      }finally{
        scanning=false;$('audit-cancel').hidden=true;controls(false);
      }
    }
    function update(){
      if(!scanned)return;
      const palette=getPalette(),issues=classify(all,palette),byKey=new Map();
      const filter=$('review-filter').value;
      for(const item of issues){
        if(filter&&filter!==(isColor(item.type)?'color':item.type))continue;
        const key=[item.type,item.value,item.suggest].join('|');
        if(!byKey.has(key))byKey.set(key,{key,entries:[]});
        byKey.get(key).entries.push(item);
      }
      const before=hit();
      groups=[...byKey.values()];
      group=groups.find(g=>g.entries.includes(before))||null;
      index=group?group.entries.indexOf(before):-1;
      $('review-summary').textContent='確認候補 '+issues.length+'件'+(filter?'　表示 '+groups.reduce((n,g)=>n+g.entries.length,0)+'件':'');
      const colors=$('review-colors');colors.replaceChildren();
      const seen=new Set();
      for(const item of all){
        if(!isColor(item.type)||item.done||seen.has(item.value))continue;
        seen.add(item.value);
        const row=document.createElement('div');row.className='entry';
        const swatch=document.createElement('span');swatch.className='swatch';swatch.style.backgroundColor=item.value;
        const button=document.createElement('button');button.textContent='登録';
        if(palette.colors.some(c=>c.value===item.value)){
          button.setAttribute('data-boundary','');button.disabled=true;button.textContent='登録済み';
        }
        button.addEventListener('click',()=>action(()=>register('colors',item.value,'')));
        row.append(swatch,item.value,button);colors.append(row);
      }
      $('review-palette').hidden=!seen.size;
      draw();
    }
    function draw(){
      const list=$('review-list'),offset=list.scrollTop;
      list.replaceChildren();
      for(const g of groups){
        const item=g.entries[0];
        const button=document.createElement('button');button.className='issue';
        button.setAttribute('aria-pressed',String(group===g));
        const main=document.createElement('span'),title=document.createElement('strong'),detail=document.createElement('small');
        title.textContent=describe(item.type,item.value);
        detail.textContent=item.type==='outside'?'スライドの境界を確認':labels[item.type]+' · '+item.reason;
        main.append(title,detail);const count=document.createElement('span');count.textContent=g.entries.length+'か所';
        button.append(main,count);list.append(button);
        button.addEventListener('click',()=>action(()=>choose(g,0)));
      }
      list.scrollTop=offset;
      const item=hit();fixes=[];
      $('review-detail').hidden=!item;
      if(!item){controls();return;}
      $('review-place').textContent='スライド '+item.slideNumber+'　'+(index+1)+' / '+group.entries.length+
        (item.row!==undefined?'　表 '+(item.row+1)+'行'+(item.col+1)+'列':'');
      $('review-sample').textContent=(item.text||item.name).slice(0,120);
      const select=$('review-fix');select.replaceChildren();
      if(!item.mixedCell){
        if(item.axis)fixes=[{label:axisLabel[item.axis]+'を '+mm(item.suggest)+' に変更',value:item.suggest}];
        else if(item.type==='outside'){
          if(item.width<=item.pw&&item.height<=item.ph)fixes=[{label:'サイズを保って内側に移動',value:true}];
        }else{
          const base=paletteValues(getPalette(),item.type);
          const candidates=[...new Set(base.concat(all.filter(o=>!o.done&&o.type===item.type).map(o=>o.value)))];
          fixes=candidates.filter(v=>String(v).toLowerCase()!==String(item.value).toLowerCase()).map(value=>({value,label:describe(item.type,value)}));
        }
      }
      const placeholder=document.createElement('option');placeholder.value='';placeholder.textContent='変更先を選択';select.append(placeholder);
      fixes.forEach((fix,i)=>{const option=document.createElement('option');option.textContent=fix.label;option.value=String(i);select.append(option);});
      if(fixes.length===1)select.value='0';
      select.hidden=$('review-apply').hidden=!fixes.length;
      $('review-fix-label').textContent=fixes.length?'変更先':item.mixedCell?'混在セルは表で編集してください。':'位置の確認のみ';
      controls();
    }
    async function locate(item,fix){
      const stale=()=>{throw new Error('対象が編集されました。再チェックしてください。');};
      await PowerPoint.run(async context=>{
        const pres=context.presentation,slide=pres.slides.getItem(item.slideId);
        const shape=slide.shapes.getItem(item.shapeId);
        shape.load('type,id');await context.sync();
        if(shape.id!==item.shapeId||shape.type!==item.kind)stale();
        if(fix){
          const selected=pres.getSelectedSlides();selected.load('items/id');await context.sync();
          if(selected.items.length!==1||selected.items[0].id!==item.slideId)stale();
        }
        let range=null;
        if(fields[item.type]){
          const property=fields[item.type];let font;
          if(item.row!==undefined){
            const cell=shape.getTable().getCellOrNullObject(item.row,item.col);
            cell.load('text');await context.sync();
            if(cell.isNullObject||cell.text.slice(item.start,item.start+item.length)!==item.text)stale();
            if(!item.mixedCell){
              if(cell.text!==item.text)stale();
              font=cell.font;
            }else if(fix)stale();
          }else{
            const frame=shape.getTextFrameOrNullObject();frame.load('hasText');await context.sync();
            if(frame.isNullObject||!frame.hasText)stale();
            const full=frame.textRange;full.load('text');await context.sync();
            if(full.text.slice(item.start,item.start+item.length)!==item.text)stale();
            range=full.getSubstring(item.start,item.length);font=range.font;
          }
          if(font){
            font.load(property);await context.sync();
            const actual=property==='color'?C.color(font.color):font[property];
            if(actual!==item.value)stale();
            if(fix){
              if(property==='size'&&range&&['TextBox','GeometricShape'].includes(item.kind)){
                const frame=range.getParentTextFrame();
                shape.load('left,top,width,height');await context.sync();
                const {left,top,width,height}=shape;
                frame.autoSizeSetting='AutoSizeNone';font.size=fix.value;
                if(item.kind==='TextBox'){frame.wordWrap=false;frame.autoSizeSetting='AutoSizeShapeToFitText';}
                await context.sync();
                shape.left=left;shape.top=top;
                if(item.kind==='GeometricShape'){shape.width=width;shape.height=height;}
              }else font[property]=fix.value;
            }
          }
        }else if(item.type==='fill'||item.type==='line'){
          const fill=item.type==='fill',obj=fill?shape.fill:shape.lineFormat;
          obj.load(fill?'type,foregroundColor':'visible,color');await context.sync();
          if((fill?obj.type!=='Solid':!obj.visible)||C.color(fill?obj.foregroundColor:obj.color)!==item.value)stale();
          if(fix){if(fill)obj.setSolidColor(fix.value);else obj.color=fix.value;}
        }else{
          shape.load('left,top,width,height,rotation');
          const page=item.type==='outside'?pres.pageSetup:null;
          if(page)page.load('slideWidth,slideHeight');
          await context.sync();
          if(shape.rotation%360||['left','top','width','height'].some(k=>!near(shape[k],item[k])))stale();
          if(page&&(!near(page.slideWidth,item.pw)||!near(page.slideHeight,item.ph)))stale();
          if(fix){
            if(item.type==='outside'){
              shape.left=Math.max(0,Math.min(item.pw-item.width,item.left));
              shape.top=Math.max(0,Math.min(item.ph-item.height,item.top));
            }else shape[item.axis]=fix.value;
          }
        }
        if(!fix){
          pres.setSelectedSlides([item.slideId]);await context.sync();
          if(range)range.setSelected();else slide.setSelectedShapes([item.shapeId]);
        }
        await context.sync();
      });
    }
    async function choose(g,n){
      if(!g?.entries[n])return;
      const selected=g.entries[n];
      group=null;index=-1;draw();
      await locate(selected);
      group=g;index=n;draw();
      const workspace=$('workspace');
      if($('review-detail').getBoundingClientRect().bottom>workspace.getBoundingClientRect().bottom){
        $('review-summary').scrollIntoView({block:'start'});
        $('review-detail').scrollIntoView({block:'nearest'});
      }
      status('スライド '+selected.slideNumber+' を選択しました。','success');
    }
    async function fixOne(){
      const item=hit(),choice=$('review-fix').value;
      if(choice===''||!item||!fixes[Number(choice)])throw new Error('変更先を選択してください。');
      const next=group.entries[index+1]||group.entries[index-1];
      const change=fixes[Number(choice)];
      await locate(item,change);
      item.done=true;
      if(item.type==='font'||item.type==='size'||isColor(item.type)){
        all.push({...item,done:false,value:change.value});
      }
      update();
      const nextGroup=groups.find(g=>g.entries.includes(next));
      if(nextGroup){
        try{await choose(nextGroup,nextGroup.entries.indexOf(next));}
        catch(_){status('1か所を変更しました。次の候補は再チェックしてください。','warning');return;}
      }
      status(nextGroup?'1か所を変更し、次の候補を選択しました。':'1か所を変更しました。再チェックで結果を更新できます。','success');
    }
    $('review-scan').addEventListener('click',()=>action(scan));
    $('review-filter').addEventListener('change',update);
    $('audit-scope').addEventListener('change',reset);
    $('audit-cancel').addEventListener('click',()=>{if(scanning){cancelled=true;controls(false);}});
    $('review-prev').addEventListener('click',()=>action(()=>choose(group,index-1)));
    $('review-next').addEventListener('click',()=>action(()=>choose(group,index+1)));
    $('review-apply').addEventListener('click',()=>action(fixOne));
    return {controls,update};
  }
  root.FileStyleReview={create,classify,compareLayout};
})(window);
