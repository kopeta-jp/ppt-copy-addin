(function(){
  'use strict';
  const C=window.FileStyleCore;
  if(!C?.textStyle||!C?.offset){
    document.addEventListener('DOMContentLoaded',()=>{
      const notice=document.getElementById('status');
      notice.textContent='更新ファイルが揃っていません。file-style-core.js の配置を確認してください。';
      notice.className='error';
    });
    return;
  }
  let review=null;
  let palette=C.clean(null), ready=false, busy=false, exportUrl=null, slideUrl=null, audit=null;
  const $=id=>document.getElementById(id);
  let panel='style-panel',lastPanel=panel,statusTimer,needsRefresh=false;
  const scrollPositions=new Map();
  let keyShape=null,anchor=0;
  const kinds=['textStyles','colors','fonts','sizes','dimensions','roundings','offsets'];
  function status(message,type=''){
    clearTimeout(statusTimer);
    $('status').textContent=message;
    $('status').className=type;
    $('feedback').hidden=!message;
    $('feedback').setAttribute('data-tone',type);
    $('dismiss-status').hidden=!type||!ready;
    if(type==='success')statusTimer=setTimeout(()=>{$('feedback').hidden=true;},3500);
  }
  function controls(){
    const locked=!ready||busy;
    document.querySelectorAll('button:not(dialog button):not(#dismiss-status),input:not([readonly]),select').forEach(b=>{
      b.disabled=locked||b.hasAttribute('data-boundary');
    });
    $('slide-retry').disabled=locked||!pendingPicture;
    if(audit)audit.controls(!locked);
    if(review)review.controls(!locked);
  }
  async function action(fn){
    if(!ready||busy)return;
    const before=document.activeElement;
    busy=true;controls();status('処理中…');
    try{await fn();}
    catch(error){console.error(error);status(error.message||'処理に失敗しました。','error');}
    finally{
      if(needsRefresh){
        needsRefresh=false;
        try{await refresh();}catch(_){status('登録内容を更新できません。設定から再読み込みしてください。','warning');}
      }
      busy=false;controls();
      if($('status').textContent==='処理中…')status('');
      if(before?.isConnected&&document.activeElement===document.body)before.focus({preventScroll:true});
    }
  }
  function switchPanel(next){
    if(panel===next)return;
    if(next==='settings-panel'){lastPanel=panel;renderManager();renderLibrary();}
    scrollPositions.set(panel,$('workspace').scrollTop);
    panel=next;
    for(const id of ['style-panel','image-panel','audit-panel','settings-panel'])$(id).hidden=id!==panel;
    document.querySelectorAll('nav button,#settings').forEach(b=>b.setAttribute('aria-pressed',String(b.getAttribute('aria-controls')===panel)));
    $('workspace').scrollTop=scrollPositions.get(panel)||0;
    status('');
  }
  function toggleDrawer(button,open){
    const fields=$(button.getAttribute('aria-controls'));
    fields.hidden=!open;
    button.setAttribute('aria-expanded',String(open));
    button.textContent=open?'−':'＋';
    if(open)fields.querySelector('input:not([type=color])')?.focus();
    else button.focus({preventScroll:true});
  }
  function confirmAction(title,detail,verb,primary=false){
    return new Promise(resolve=>{
      const dialog=$('confirmation');
      $('question').textContent=title;$('detail').textContent=detail;
      $('proceed').textContent=verb;
      $('proceed').className=primary?'primary':'danger';
      if(!dialog.showModal){resolve(false);status('確認画面を開けないため、中止しました。','warning');return;}
      dialog.returnValue='';
      dialog.addEventListener('close',()=>resolve(dialog.returnValue==='yes'),{once:true});
      dialog.showModal();
    });
  }
  function bindUI(){
    document.querySelectorAll('nav button').forEach(button=>button.addEventListener('click',()=>switchPanel(button.getAttribute('aria-controls'))));
    $('settings').addEventListener('click',()=>switchPanel(panel==='settings-panel'?lastPanel:'settings-panel'));
    $('settings-done').addEventListener('click',()=>{switchPanel(lastPanel);$('settings').focus();});
    $('dismiss-status').addEventListener('click',()=>status(''));
    $('abort').addEventListener('click',()=>$('confirmation').close('no'));
    $('proceed').addEventListener('click',()=>$('confirmation').close('yes'));
    document.querySelectorAll('[data-anchor]').forEach(button=>button.addEventListener('click',()=>{
      anchor=Number(button.getAttribute('data-anchor'));
      document.querySelectorAll('[data-anchor]').forEach(b=>b.setAttribute('aria-pressed',String(button===b)));
      $('anchor-name').textContent='基準点　'+button.title;
    }));
    document.querySelectorAll('[data-factor]').forEach(button=>button.addEventListener('click',()=>{
      $('scale-percent').value=button.getAttribute('data-factor');action(()=>scaleSelection($('scale-percent').value));
    }));
    $('fit-inside').addEventListener('click',()=>action(()=>fitToSlide(true)));
    $('fit-cover').addEventListener('click',()=>action(coverSlide));
    $('swap-positions').addEventListener('click',()=>action(swapPositions));
    $('grid-form').addEventListener('submit',e=>{e.preventDefault();action(arrangeImages);});
    $('text-style-form').addEventListener('submit',event=>{event.preventDefault();action(captureTextStyle);});
    $('key-capture').addEventListener('click',()=>action(captureKey));
    $('key-clear').addEventListener('click',()=>displayKey(null));
    document.querySelectorAll('[data-key]').forEach(button=>button.addEventListener('click',()=>action(()=>applyKey(button.getAttribute('data-key')))));
    bindLibrary();
    $('manage-kind').addEventListener('change',renderManager);
    $('slide-close').addEventListener('click',()=>{
      const trigger=pendingPicture?.selection?'selection-copy':'slide-copy';
      clearSlide();status('');$(trigger).focus();
    });
    document.querySelectorAll('.expand').forEach(button=>{
      const fields=$(button.getAttribute('aria-controls'));
      button.addEventListener('click',()=>toggleDrawer(button,fields.hidden));
      fields.addEventListener('keydown',event=>{if(event.key==='Escape')toggleDrawer(button,false);});
    });
    for(const id of ['round-copy','round-replace'])$(id).addEventListener('change',()=>{$('replace-notice').hidden=!$('round-replace').checked;});
    $('rounding-fields').addEventListener('submit',event=>{event.preventDefault();action(captureRounding);});
  }
  // Explicit snapshots only. Never store slide bytes, text or audit results here.
  let libraryUrl=null;
  const libraryPrefix=()=>String(Office.context.partitionKey||'')+'|fileStyle.b7d69d54.library.v1/';
  const libraryKey=name=>libraryPrefix()+name;
  function readSnapshot(name){
    const raw=window.localStorage.getItem(libraryKey(name));
    if(!raw)throw new Error('案件を読み込めません。設定を開き直してください。');
    return {raw,data:C.parseStyles(raw)};
  }
  function countStyles(data){
    return kinds.reduce((n,kind)=>n+data[kind].length,0);
  }
  function describeSet(data){
    return [['文字スタイル',data.textStyles],['色',data.colors],['フォント',data.fonts],
      ['サイズ',data.sizes],['角丸',data.roundings],['オフセット',data.offsets],['寸法',data.dimensions]]
      .filter(([,items])=>items.length).map(([name,items])=>name+'\u00a0'+items.length).join('・');
  }
  function clearLibraryDownload(){
    if(libraryUrl)URL.revokeObjectURL(libraryUrl);
    libraryUrl=null;$('library-download').hidden=true;$('library-download').removeAttribute('href');
  }
  function showSet(){
    clearLibraryDownload();
    const name=$('library-select').value;
    const selected=!!name;
    $('library-items').hidden=!selected;$('library-empty').hidden=selected;
    if(!selected)return;
    try{
      const {data}=readSnapshot(name);
      $('library-count').textContent=describeSet(data);
    }catch(error){$('library-count').textContent=error.message;}
  }
  function renderLibrary(preferred){
    const select=$('library-select'),current=preferred||select.value;
    select.replaceChildren();
    try{
      const storage=window.localStorage,prefix=libraryPrefix(),names=[];
      for(let i=0;i<storage.length;i++){
        const key=storage.key(i);
        if(key?.startsWith(prefix))names.push(key.slice(prefix.length));
      }
      for(const name of names.sort((a,b)=>a.localeCompare(b,'ja'))){
        const option=document.createElement('option');option.value=name;option.textContent=name;select.append(option);
      }
      if(names.includes(current))select.value=current;
      $('library-empty').textContent='この端末に保存した案件はありません。';
      showSet();
    }catch(_){
      $('library-items').hidden=true;$('library-empty').hidden=false;
      $('library-empty').textContent='端末保存を利用できません。「スタイルの移行」をお使いください。';
    }
  }
  function writeSet(name,data,expected){
    const raw=C.exportStyles(data),key=libraryKey(name);
    if(window.localStorage.getItem(key)!==expected)throw new Error('別の画面で案件が変更されました。設定を開き直してください。');
    try{window.localStorage.setItem(key,raw);}
    catch(_){throw new Error('端末に保存できません。「スタイルの移行」から書き出してください。');}
    renderLibrary(name);
    status('この端末に「'+name+'」を保存しました。','success');
  }
  async function saveSet(overwrite){
    const name=overwrite?$('library-select').value:$('library-name').value.trim();
    if(!name||name.length>60)throw new Error('案件名を入力してください。');
    const previous=window.localStorage.getItem(libraryKey(name));
    if(!overwrite&&previous!==null)throw new Error('同名の案件があります。別名で保存するか、上書き保存を選択してください。');
    if(overwrite&&previous===null)throw new Error('案件が変更されました。設定を開き直してください。');
    await refresh();
    if(!countStyles(palette))throw new Error('先にこの資料で書式を登録してください。');
    if(overwrite&&!await confirmAction('案件を上書きしますか？','端末の「'+name+'」を、今の資料の登録内容に更新します。','上書き'))return;
    writeSet(name,palette,previous);
    $('library-name').value='';
  }
  async function useSet(replace){
    const name=$('library-select').value;
    const {raw,data}=readSnapshot(name);
    if(!countStyles(data))throw new Error('この案件には登録内容がありません。');
    if(!replace){await importText(raw);return;}
    await refresh();
    const initial=JSON.stringify(palette);
    if(!await confirmAction('この資料の登録内容を入れ替えますか？','「'+name+'」の設定に入れ替えます。現在の登録内容は消えます。スライド上の文字や図形は変更しません。','入れ替える'))return;
    await refresh();
    if(JSON.stringify(palette)!==initial||window.localStorage.getItem(libraryKey(name))!==raw)throw new Error('確認中に内容が変更されました。もう一度お試しください。');
    // Older, retired spacing data has no controls and stays attached to its source document.
    data.lineSpacings=palette.lineSpacings;
    await persist(data);
    if(C.bytes(data)<C.warning)status('「'+name+'」の設定に入れ替えました。閉じる前に ⌘S','success');
  }
  async function removeSet(){
    const name=$('library-select').value,key=libraryKey(name);
    const before=window.localStorage.getItem(key);
    if(!name||!before)throw new Error('案件を選択してください。');
    if(!await confirmAction('保存した案件を削除しますか？','この端末の「'+name+'」を削除します。資料の登録内容は残ります。','削除'))return;
    if(window.localStorage.getItem(key)!==before)throw new Error('保存内容が変更されました。もう一度確認してください。');
    window.localStorage.removeItem(key);renderLibrary();status('端末から案件を削除しました。','success');
  }
  function bindLibrary(){
    $('library-form').addEventListener('submit',e=>{e.preventDefault();action(()=>saveSet(false));});
    $('library-select').addEventListener('change',showSet);
    $('library-load').addEventListener('click',()=>action(()=>useSet(false)));
    $('library-replace').addEventListener('click',()=>action(()=>useSet(true)));
    $('library-remove').addEventListener('click',()=>action(removeSet));
    $('library-update').addEventListener('click',()=>action(()=>saveSet(true)));
    $('library-export').addEventListener('click',()=>action(async()=>{
      const name=$('library-select').value,{raw}=readSnapshot(name);
      clearLibraryDownload();
      libraryUrl=URL.createObjectURL(new Blob([raw],{type:'application/json;charset=utf-8'}));
      const link=$('library-download');
      link.href=libraryUrl;link.download='style-kit-'+name.replace(/[\\/:*?"<>|]/g,'_')+'.json';
      link.hidden=false;link.click();status('案件の設定を書き出しました。','success');
    }));
    window.addEventListener('storage',event=>{
      if(panel==='settings-panel'&&!busy&&(!event.key||event.key.startsWith(libraryPrefix())))renderLibrary();
    });
    window.addEventListener('unload',clearLibraryDownload);
  }
  function itemName(kind,item){
    if(kind==='textStyles')return item.label+' · '+item.name+' · '+item.size+' pt · '+item.color;
    if(kind==='fonts')return item.value;
    if(kind==='roundings')return item.mode==='radius'?
      item.label+' · '+(item.value*25.4/72).toFixed(2)+' mm':item.label+'（旧・再登録）';
    if(kind==='colors'&&item.label!==item.value)return item.label+' '+item.value;
    return item.label;
  }
  function swatch(value){
    const sample=document.createElement('span');
    sample.className='swatch';sample.style.backgroundColor=value;return sample;
  }
  function empty(list){
    const p=document.createElement('p');p.className='hint';p.textContent='未登録';list.append(p);
  }
  async function manage(kind,item,delta){
    const name=itemName(kind,item);
    if(!delta&&!await confirmAction('登録を削除しますか？',name+' をこのファイルの一覧から削除します。','削除'))return;
    await refresh();
    const next=C.clean(palette),items=next[kind];
    const at=items.findIndex(x=>x.value===item.value&&x.mode===item.mode);
    if(at<0||items[at].label!==item.label||at+delta<0||at+delta>=items.length)throw new Error('一覧が更新されました。内容を確認してください。');
    const [moved]=items.splice(at,1);
    if(delta)items.splice(at+delta,0,moved);
    await persist(next);
    if(C.bytes(next)<C.warning)status((delta?'並べ替えました。':'登録を削除しました。')+' 閉じる前に ⌘S','success');
    $('manage-list').children[Math.min(at+delta,items.length-1)]?.scrollIntoView?.({block:'nearest'});
  }
  function renderManager(){
    const kind=$('manage-kind').value||'colors',list=$('manage-list');
    const offset=list.scrollTop;
    list.replaceChildren();
    if(!palette[kind].length)empty(list);
    palette[kind].forEach((item,i)=>{
      const name=itemName(kind,item);
      const entry=document.createElement('div');entry.className='entry manage-entry';
      if(kind==='colors')entry.append(swatch(item.value));
      const title=document.createElement('span');title.className='manage-title';title.textContent=name;
      const actions=document.createElement('div');actions.className='manage-actions';
      for(const [delta,glyph,label] of [[-1,'↑','上へ移動'],[1,'↓','下へ移動'],[0,'削除','削除']]){
        const button=document.createElement('button');
        button.textContent=glyph;button.setAttribute('aria-label',name+'を'+label);
        button.title=label;
        if(!delta)button.className='delete';
        if(i+delta<0||i+delta>=palette[kind].length){
          button.setAttribute('data-boundary','');button.disabled=true;
        }
        button.addEventListener('click',()=>action(()=>manage(kind,item,delta)));
        actions.append(button);
      }
      entry.append(title,actions);list.append(entry);
    });
    list.scrollTop=offset;
  }
  function render(){
    for(const kind of kinds){
      const list=$(kind);list.replaceChildren();
      if(!palette[kind].length&&kind!=='offsets')empty(list);
      palette[kind].forEach(item=>{
        const entry=document.createElement('div');entry.className='entry';
        const apply=document.createElement(kind==='colors'||kind==='dimensions'?'div':'button');
        apply.className=kind==='colors'?'color-card':kind==='dimensions'?'dimension-card':'apply';
        apply.title=itemName(kind,item);
        if(kind==='colors')apply.append(swatch(item.value));
        const label=kind==='fonts'?item.value:item.label;
        const text=document.createElement('span');text.className='label';text.textContent=label;
        if(kind==='textStyles'){
          const sample=document.createElement('span');sample.className='sample';
          sample.textContent='Aa';sample.style.color=item.color;sample.setAttribute('aria-hidden','true');
          const rgb=parseInt(item.color.slice(1),16);
          const brightness=((rgb>>16)*299+((rgb>>8)&255)*587+(rgb&255)*114)/1000;
          if(brightness>160)sample.style.backgroundColor='#35445c';
          sample.style.fontFamily=JSON.stringify(item.name)+',sans-serif';
          apply.append(sample);
          const pt=document.createElement('small');pt.textContent=item.size+' pt';text.append(pt);
          apply.setAttribute('aria-label',itemName(kind,item));
        }else if(kind==='roundings'&&item.mode==='radius'){
          const corner=document.createElement('span');corner.className='corner';corner.setAttribute('aria-hidden','true');
          corner.style.borderTopLeftRadius=Math.min(18,item.value*1.25)+'px';
          apply.append(corner);
          text.textContent=(item.value*25.4/72).toFixed(2)+' mm';
          if(!/^丸み \d+$/.test(label)){
            const name=document.createElement('small');name.textContent=label;text.append(name);
          }
          apply.setAttribute('aria-label',itemName(kind,item));
        }else if(kind==='offsets')text.textContent=item.value+' mm';
        else if(kind==='roundings')text.textContent=itemName(kind,item);
        else if(kind!=='fonts'){
          const value=document.createElement('small');
          value.textContent=kind==='sizes'?`${item.value} pt`:kind==='dimensions'?`${item.value} cm`:item.value;
          if(label!==value.textContent)text.append(value);
        }
        apply.append(text);
        if(kind==='colors'){
          const actions=document.createElement('div');actions.className='color-actions';
          for(const [target,caption] of [['text','文字'],['fill','塗り'],['line','線']]){
            const button=document.createElement('button');button.className='color-action';button.textContent=caption;
            button.title=`${item.value}を${caption}に適用`;button.setAttribute('aria-label',`${item.label}を${caption}に適用`);
            button.addEventListener('click',()=>action(()=>applyStyle(kind,item.value,target)));actions.append(button);
          }
          apply.append(actions);
        }else if(kind==='dimensions'){
          const actions=document.createElement('div');actions.className='dimension-actions';
          for(const [axis,caption] of [['width','横幅'],['height','縦幅']]){
            const button=document.createElement('button');button.textContent=caption;
            button.setAttribute('aria-label',`${caption}を${item.value} cmに合わせる`);
            button.addEventListener('click',()=>action(()=>applyDimension(item.value,axis)));actions.append(button);
          }
          apply.append(actions);
        }else if(kind==='offsets')apply.addEventListener('click',()=>action(()=>applyPaths('offset',item.value)));
        else apply.addEventListener('click',()=>action(()=>kind==='roundings'?applyRounding(item):applyStyle(kind,kind==='textStyles'?item:item.value)));
        entry.append(apply);list.append(entry);
      });
    }
    const choices=$('path-palette');choices.replaceChildren();
    for(const entry of palette.colors){const option=document.createElement('option');option.value=entry.value;choices.append(option);}
    if(panel==='settings-panel')renderManager();
    if(review)review.update();
    const size=C.bytes(palette);$('capacity').textContent=`登録データ：約 ${(size/1024).toFixed(1)} KB`;
    controls();
  }
  function callback(method){return new Promise((resolve,reject)=>method(result=>result.status===Office.AsyncResultStatus.Succeeded?resolve():reject(new Error(result.error?.message||'ファイル内の登録情報にアクセスできませんでした。'))));}
  async function refresh(){
    await callback(cb=>Office.context.document.settings.refreshAsync(cb));
    const current=C.clean(Office.context.document.settings.get(C.key));
    if(JSON.stringify(current)!==JSON.stringify(palette)){palette=current;render();}
  }
  async function persist(next){
    if(JSON.stringify(next)===JSON.stringify(palette)){status('登録済みです。','success');return;}
    const size=C.bytes(next);if(size>C.limit)throw new Error('登録データが64 KBを超えました。保存を停止しました。');
    const settings=Office.context.document.settings,previous=settings.get(C.key);
    settings.set(C.key,next);
    try{await callback(cb=>settings.saveAsync({overwriteIfStale:false},cb));}
    catch(error){if(previous==null)settings.remove(C.key);else settings.set(C.key,previous);throw new Error('登録情報を保存できませんでした。再読み込み後に再試行してください。 '+error.message);}
    palette=next;render();
    status(size>=C.warning?'登録データが32 KBを超えました。容量を確認してください。閉じる前に ⌘S で保存してください。':'ファイル内に登録しました。閉じる前に ⌘S で保存してください。',size>=C.warning?'warning':'success');
  }
  async function register(kind,value,label){await refresh();await persist(C.add(palette,kind,value,label));}
  async function exportStyles(){
    await refresh();
    if(exportUrl)URL.revokeObjectURL(exportUrl);
    const text=C.exportStyles(palette);
    exportUrl=URL.createObjectURL(new Blob([text],{type:'application/json;charset=utf-8'}));
    const link=$('download-styles');link.href=exportUrl;link.download='file-style-styles.json';
    $('export-result').hidden=false;$('export-json').value=text;
    link.click();
    status('書き出しました。','success');
  }
  async function importText(text){
    const incoming=C.parseStyles(text);
    await refresh();
    const merged=C.mergeStyles(palette,incoming);
    const a=merged.added;
    if(a.colors+a.fonts+a.sizes+a.dimensions+a.roundings+a.offsets+a.textStyles===0){status(a.lineSpacings?'行間機能は廃止されています。登録情報は変更していません。':'すべて登録済みでした。登録情報は変更していません。','success');return;}
    await persist(merged.palette);
    const large=C.bytes(merged.palette)>=C.warning;
    status(`追加：文字スタイル ${a.textStyles}・色 ${a.colors}・フォント ${a.fonts}・サイズ ${a.sizes}・寸法 ${a.dimensions}・角丸 ${a.roundings}・オフセット ${a.offsets}。${large?'登録データが32 KBを超えています。':''} ⌘Sで保存。`,large?'warning':'success');
  }
  async function textTargets(context,shapes){
    const selected=context.presentation.getSelectedTextRangeOrNullObject();selected.load('text');await context.sync();
    if(!selected.isNullObject&&selected.text.length>0)return [selected];
    const tableShapes=shapes.filter(s=>s.type==='Table');
    if(tableShapes.length&&!Office.context.requirements.isSetSupported('PowerPointApi','1.9'))throw new Error('表内の文字変更にはPowerPointApi 1.9以上が必要です。PowerPointを更新してください。');
    const frames=shapes.filter(s=>s.type!=='Table').map(s=>s.getTextFrameOrNullObject());frames.forEach(f=>f.load('hasText'));
    const tables=tableShapes.map(s=>s.getTable());tables.forEach(t=>t.load('rowCount,columnCount'));await context.sync();
    const ranges=frames.filter(f=>!f.isNullObject&&f.hasText).map(f=>f.textRange);
    ranges.coveredCount=ranges.length+tables.length;
    const cells=[];
    for(const table of tables){
      for(let row=0;row<table.rowCount;row++)for(let col=0;col<table.columnCount;col++){
        const cell=table.getCellOrNullObject(row,col);cell.load('text');cells.push(cell);
        if(cells.length%256===0)await context.sync();
      }
    }
    if(cells.length%256)await context.sync();
    const validCells=cells.filter(c=>!c.isNullObject);
    for(const cell of validCells)ranges.push({font:cell.font,cell,text:cell.text});
    ranges.tableCellCount=validCells.length;
    return ranges;
  }
  async function selection(context){const selected=context.presentation.getSelectedShapes();selected.load('items/type');await context.sync();return selected.items;}
  async function textSizeTargets(context,ranges){
    const targets=[];
    for(const range of ranges){
      if(range.cell)continue;
      const frame=range.getParentTextFrame(),shape=frame.getParentShape();
      shape.load('type,width,height,left,top');targets.push({frame,shape});
    }
    if(targets.length)await context.sync();
    return targets.filter(t=>['TextBox','GeometricShape'].includes(t.shape.type)).map(t=>({...t,isTextBox:t.shape.type==='TextBox',width:t.shape.width,height:t.shape.height,left:t.shape.left,top:t.shape.top}));
  }
  const supported=s=>['GeometricShape','TextBox','Line','Freeform','Callout'].includes(s.type);
  const supportsFill=s=>supported(s)&&s.type!=='Line';
  const supportsLine=s=>supported(s)||s.type==='Image';
  async function selectedLeaves(context,shapes){
    const result=[];let pending=shapes.map(shape=>({shape,inGroup:false})),visited=0;
    // Walk groups without ungrouping or rebuilding slides. Finish reads before writes.
    for(let depth=0;pending.length;depth++){
      if(depth>32||(visited+=pending.length)>2000)throw new Error('対象の図形が多すぎます。少数ずつ選択してください。');
      const groups=[];
      for(const item of pending){
        if(item.shape.type==='Group'){
          const children=item.shape.group.shapes;children.load('items/type');groups.push(children);
        }else result.push(item);
      }
      if(!groups.length)break;
      await context.sync();
      pending=groups.flatMap(children=>children.items.map(shape=>({shape,inGroup:true})));
    }
    return result;
  }
  async function capture(kind){
    const values=await PowerPoint.run(async context=>{
      const shapes=await selection(context),found=[];
      if(kind==='colors'){
        const objects=shapes.filter(supportsLine);
        objects.forEach(s=>{if(supportsFill(s))s.fill.load('type,foregroundColor');s.lineFormat.load('visible,color');});
        await context.sync();
        objects.forEach(s=>{if(supportsFill(s)&&s.fill.type==='Solid')found.push(s.fill.foregroundColor);if(s.lineFormat.visible)found.push(s.lineFormat.color);});
      }
      {
        const ranges=await textTargets(context,shapes);if(!ranges.length&&kind!=='colors')throw new Error('文字のあるオブジェクト、または文字範囲を選択してください。');
        const property=kind==='fonts'?'name':kind==='sizes'?'size':'color';
        for(let i=0;i<ranges.length;i+=256){
          for(const r of ranges.slice(i,i+256))r.font.load(property);
          await context.sync();
        }
        let chars=0;const fragments=[],cellFragments=[];
        for(const range of ranges){
          if(range.cell&&range.text.length===0)continue;
          if(range.font[property])found.push(range.font[property]);
          else if(range.cell){range.cell.load('textRuns');cellFragments.push(range.cell);}
          else {range.load('text');fragments.push(range);}
        }
        if(cellFragments.length){await context.sync();cellFragments.forEach(cell=>cell.textRuns.forEach(run=>{if(run.font?.[property])found.push(run.font[property]);}));}
        if(fragments.length){
          await context.sync();
          chars=fragments.reduce((total,range)=>total+range.text.length,0);
          if(chars>4000)throw new Error('書式が混在した文字が4,000文字を超えています。登録したい部分を範囲選択してください。');
          const parts=[];
          async function collect(){
            if(!parts.length)return;
            await context.sync();
            parts.forEach(p=>{if(p.font[property])found.push(p.font[property]);});
            parts.length=0;
          }
          for(const range of fragments){
            let at=0;
            for(const ch of range.text){
              const part=range.getSubstring(at,ch.length);at+=ch.length;
              part.font.load(property);parts.push(part);
              if(parts.length>=256)await collect();
            }
          }
          await collect();
        }
      }
      return [...new Set(found.map(v=>kind==='colors'?C.color(v):v).filter(Boolean))];
    });
    if(!values.length){
      if(kind==='fonts')throw new Error('選択範囲のフォントを取得できませんでした。');
      throw new Error('登録できる値がありません。対象を選ぶか、手入力してください。');
    }
    await refresh();
    let next=palette;
    const label=kind==='colors'&&!$('color-form').hidden?$('color-name').value:'';
    for(const value of values)next=C.add(next,kind,value,label);
    await persist(next);
  }
  async function captureTextStyle(){
    const label=$('text-style-name').value.trim();
    const style=await PowerPoint.run(async context=>{
      const ranges=await textTargets(context,await selection(context));
      if(!ranges.length)throw new Error('登録する文字を選択してください。');
      for(let i=0;i<ranges.length;i+=128){
        ranges.slice(i,i+128).forEach(r=>r.font.load('name,size,color'));await context.sync();
      }
      const styles=ranges.filter(r=>!r.cell||r.text).map(r=>C.textStyle(r.font,label));
      if(!styles.length||styles.some(s=>s.value!==styles[0].value))throw new Error('同じ書式の文字を選択してください。');
      return styles[0];
    });
    await register('textStyles',style,label);
    $('text-style-name').value='';
  }
  function displayKey(sample){
    keyShape=sample;
    $('key-options').hidden=!sample;
    $('key-label').textContent=sample?sample.label:'未設定';
    document.querySelectorAll('[data-key]').forEach(btn=>{
      const value=sample?.[btn.getAttribute('data-key')];
      if(value==null)btn.setAttribute('data-boundary','');
      else btn.removeAttribute('data-boundary');
      btn.disabled=value==null;
    });
  }
  async function captureKey(){
    const sample=await PowerPoint.run(async context=>{
      const shapes=await selection(context);
      if(shapes.length!==1)throw new Error('基準にするオブジェクトを1つ選択してください。');
      const shape=shapes[0],s={};
      shape.load('name,width,height');
      const line=supportsLine(shape)?shape.lineFormat:null;
      if(line)line.load('visible,weight');
      const frame=scaleTextTypes.has(shape.type)?shape.getTextFrameOrNullObject():null;
      if(frame)frame.load('hasText');
      await context.sync();
      if(['Image','GeometricShape','TextBox'].includes(shape.type)&&shape.width>0&&shape.height>0){
        s.width=shape.width;s.height=shape.height;s.both=true;
      }
      if(line?.visible&&line.weight>0)s.line=line.weight;
      if(frame&&!frame.isNullObject&&frame.hasText){
        const font=frame.textRange.font;font.load('size');await context.sync();
        if(C.size(font.size)!=null)s.size=font.size;
      }
      if(shape.type==='GeometricShape'&&Office.context.requirements.isSetSupported('PowerPointApi','1.10')){
        const {rounded,geometry}=await roundedSelection(context,shapes);
        if(rounded.length===1)s.round=await radiusOf(context,shape,geometry);
      }
      if(!Object.keys(s).length)throw new Error('基準に使える寸法や書式を取得できません。');
      const cm=v=>(v*2.54/72).toFixed(2);
      s.label=(shape.name||'選択した図形')+(s.width?' · '+cm(s.width)+' × '+cm(s.height)+' cm':'');
      return s;
    });
    displayKey(sample);status('基準を取得しました。合わせる対象を選択してください。','success');
  }
  async function applyKey(axis){
    const sample=keyShape;
    if(sample?.[axis]==null)throw new Error('基準を設定してください。');
    if(axis==='size')return applyStyle('sizes',sample.size);
    if(axis==='round')return applyRounding(sample.round);
    if(axis==='line'){
      const count=await PowerPoint.run(async context=>{
        const shapes=await selection(context),lines=shapes.filter(supportsLine).map(s=>s.lineFormat);
        lines.forEach(l=>l.load('visible'));await context.sync();
        const active=lines.filter(l=>l.visible);
        if(!active.length)throw new Error('線のあるオブジェクトを選択してください。');
        active.forEach(l=>l.weight=sample.line);await context.sync();return active.length;
      });
      status(count+'件の線幅を合わせました。','success');return;
    }
    return applyDimension(0,axis,sample);
  }
  async function applyStyle(kind,value,target){
    const result=await PowerPoint.run(async context=>{
      const shapes=await selection(context);let count=0,skipped=0,tableCellCount=0,heightFitCount=0;
      if(kind==='fonts'||kind==='sizes'||kind==='textStyles'||target==='text'){
        const ranges=await textTargets(context,shapes);if(!ranges.length)throw new Error('文字のあるオブジェクト、または文字範囲を選択してください。');
        const sizeTargets=kind==='sizes'||kind==='textStyles'?await textSizeTargets(context,ranges):[];
        const fit=sizeTargets.filter(item=>item.isTextBox);
        // Disable any previous shape-to-text fit before changing text size.
        // Geometric shapes stay fixed; text boxes fit their unwrapped text in both dimensions.
        for(const item of sizeTargets)item.frame.autoSizeSetting='AutoSizeNone';
        for(const range of ranges){
          if(kind==='textStyles'){
            range.font.name=value.name;range.font.size=value.size;range.font.color=value.color;
          }else if(kind==='fonts')range.font.name=value;
          else if(kind==='sizes')range.font.size=value;
          else range.font.color=value;
          count++;
        }
        for(const item of fit){item.frame.wordWrap=false;item.frame.autoSizeSetting='AutoSizeShapeToFitText';}
        if(sizeTargets.length){
          await context.sync();
          for(const item of sizeTargets){
            item.shape.left=item.left;item.shape.top=item.top;
            if(!item.isTextBox){item.shape.width=item.width;item.shape.height=item.height;}
          }
          heightFitCount=fit.length;
        }
        skipped=Math.max(0,shapes.length-(ranges.coveredCount??ranges.length));
        tableCellCount=ranges.tableCellCount||0;
      }else{
        const clear=kind==='colors'&&value===null;
        const objects=target==='fill'||clear
          ? (await selectedLeaves(context,shapes))
            .filter(({shape,inGroup})=>target!=='fill'||!inGroup||shape.type!=='TextBox').map(({shape})=>shape)
          : shapes;
        if(target==='line'&&!clear){
          shapes.filter(supportsLine).forEach(s=>s.lineFormat.load('visible,weight,transparency'));
          await context.sync();
        }
        for(const shape of objects){if(!(target==='fill'?supportsFill(shape):supportsLine(shape))){skipped++;continue;}
          if(target==='fill'){
            if(clear)shape.fill.clear();
            else shape.fill.setSolidColor(value);
          }else if(clear){
            shape.lineFormat.visible=false;
          }else {
            const line=shape.lineFormat;
            const newLine=line.visible!==true;
            if(newLine||!Number.isFinite(line.weight)||line.weight<=0)line.weight=1;
            if(newLine){line.dashStyle='Solid';line.style='Single';}
            if(newLine||!Number.isFinite(line.transparency)||line.transparency>=1)line.transparency=0;
            line.color=value;line.visible=true;
          }count++;
        }
        if(!count)throw new Error('適用できる図形が選択されていません。');
      }
      await context.sync();return {count,skipped,tableCellCount,heightFitCount};
    });
    status(`${result.count}件に適用。${result.tableCellCount?` 表：${result.tableCellCount}セル。`:''}${result.skipped?` 対象外：${result.skipped}件。`:''}`,'success');
  }
  async function applyDimension(value,axis,reference=null){
    const cm=C.dimension(value);
    const keepAspect=$('dimension-keep-aspect').checked;
    if(!reference&&(cm===null||!['width','height'].includes(axis)))throw new Error('寸法が不正です。');
    const result=await PowerPoint.run(async context=>{
      const shapes=await selection(context);
      const targets=shapes.filter(s=>['Image','GeometricShape'].includes(s.type)||(reference&&s.type==='TextBox'));
      if(!targets.length)throw new Error('画像または図形を選択してください。');
      targets.forEach(s=>s.load('width,height,left,top'));await context.sync();
      const plans=targets.map(shape=>{
        const {width,height,left,top}=shape;
        if(!Number.isFinite(width)||!Number.isFinite(height)||width<=0||height<=0)throw new Error('寸法を取得できないオブジェクトがあります。');
        if(axis==='both')return {shape,width:reference.width,height:reference.height,left,top};
        const points=reference?reference[axis]:cm*72/2.54,factor=points/(axis==='width'?width:height);
        const w=axis==='width'?points:keepAspect?width*factor:width;
        const h=axis==='height'?points:keepAspect?height*factor:height;
        if(!Number.isFinite(w)||!Number.isFinite(h)||w>4032||h>4032)throw new Error('変換後のサイズが大きすぎます。小さい数値を指定してください。');
        return {shape,width:w,height:h,left,top};
      });
      const frames=plans.filter(p=>['GeometricShape','TextBox'].includes(p.shape.type)).map(p=>p.shape.getTextFrameOrNullObject());
      frames.forEach(f=>f.load('hasText'));if(frames.length)await context.sync();
      // Prevent text autofit from overriding the explicitly requested shape dimensions.
      frames.filter(f=>!f.isNullObject&&f.hasText).forEach(f=>f.autoSizeSetting='AutoSizeNone');
      for(const p of plans){p.shape.width=p.width;p.shape.height=p.height;p.shape.left=p.left;p.shape.top=p.top;}
      await context.sync();return {count:plans.length,skipped:shapes.length-plans.length};
    });
    if(reference){status(result.count+'件を基準の寸法に合わせました。'+(result.skipped?' 対象外：'+result.skipped+'件。':''),'success');return;}
    status(`${result.count}件の${axis==='width'?'横幅':'縦幅'}を${cm} cmに変更。${result.skipped?` 対象外：${result.skipped}件。`:''}`,'success');
  }
  const scaleTextTypes=new Set(['TextBox','GeometricShape','Freeform','Callout']);
  const scaleShapeTypes=new Set([...scaleTextTypes,'Group','Image','Line']);
  const textMargins=['leftMargin','rightMargin','topMargin','bottomMargin'];

  async function planFontScale(context,ranges,factor){
    const updates=[];
    let pending=ranges.map(range=>({range,full:range,start:0,length:range.text.length}));
    let probes=0;
    while(pending.length){
      const next=[];
      for(const part of pending){
        const size=part.range.font.size;
        if(Number.isFinite(size)&&size>0){
          const scaledSize=Math.round(size*factor*100)/100;
          if(scaledSize<1||scaledSize>4000)throw new Error('変更後の文字サイズが範囲外です。倍率を調整してください。');
          updates.push({font:part.range.font,size:scaledSize});
          continue;
        }
        const text=part.full.text.slice(part.start,part.start+part.length);
        if(/^[\r\n\v]*$/.test(text))continue;
        // Keep a UTF-16 surrogate pair together when probing mixed sizes.
        let half=Math.floor(part.length/2);
        const code=text.charCodeAt(half);
        if(code>=0xDC00&&code<=0xDFFF)half+=(half+1<part.length?1:-1);
        if(half<=0)throw new Error('一部の文字サイズを取得できませんでした。');
        next.push({full:part.full,start:part.start,length:half},
          {full:part.full,start:part.start+half,length:part.length-half});
      }
      if((probes+=next.length)>4000)throw new Error('文字の書式が多いため、一度に選ぶ図形を減らしてください。');
      pending=[];
      for(let offset=0;offset<next.length;offset+=256){
        const batch=next.slice(offset,offset+256);
        for(const part of batch){
          part.range=part.full.getSubstring(part.start,part.length);
          part.range.font.load('size');
        }
        await context.sync();
        pending.push(...batch);
      }
    }
    return updates;
  }

  async function scaleSelection(value){
    const percent=Number(value);
    if(!Number.isFinite(percent)||percent<1||percent>1000)throw new Error('倍率は1〜1000%で入力してください。');
    if(!Office.context.requirements.isSetSupported('PowerPointApi','1.10'))throw new Error('スケールにはPowerPointApi 1.10以上が必要です。');
    const factor=percent/100;
    const count=await PowerPoint.run(async context=>{
      const shapes=await selection(context);
      if(!shapes.length)throw new Error('拡大・縮小する図形やグループを選択してください。');
      const leaves=await selectedLeaves(context,shapes);
      if(shapes.some(shape=>!scaleShapeTypes.has(shape.type))||
         leaves.some(({shape})=>!scaleShapeTypes.has(shape.type))){
        throw new Error('表やグラフなど、スケール対象外のオブジェクトが含まれています。');
      }
      if(factor===1)return 0;

      for(const shape of shapes)shape.load('width,height,left,top');
      const frames=leaves.filter(({shape})=>scaleTextTypes.has(shape.type))
        .map(({shape})=>shape.getTextFrameOrNullObject());
      for(const frame of frames)frame.load('hasText');
      await context.sync();
      const x=Math.min(...shapes.map(s=>s.left)),y=Math.min(...shapes.map(s=>s.top));
      const right=Math.max(...shapes.map(s=>s.left+s.width)),bottom=Math.max(...shapes.map(s=>s.top+s.height));
      const left=x+(right-x)*(anchor%3)/2,top=y+(bottom-y)*Math.floor(anchor/3)/2;
      const geometry=shapes.map(shape=>({
        shape,
        width:shape.width*factor,
        height:shape.height*factor,
        left:left+(shape.left-left)*factor,
        top:top+(shape.top-top)*factor,
      }));
      if(geometry.some(p=>![p.width,p.height,p.left,p.top].every(Number.isFinite)||p.width<0||p.height<0)){
        throw new Error('選択したオブジェクトの位置や寸法を取得できません。');
      }
      const textFrames=frames.filter(frame=>!frame.isNullObject&&frame.hasText);
      const ranges=textFrames.map(frame=>{
        frame.load(['autoSizeSetting',...textMargins]);
        const range=frame.textRange;
        range.load('text');
        range.font.load('size');
        return range;
      });
      if(ranges.length)await context.sync();
      const fontUpdates=await planFontScale(context,ranges,factor);
      const frameUpdates=textFrames.map(frame=>({
        frame,
        disableAutoSize:frame.autoSizeSetting==='AutoSizeShapeToFitText',
        margins:textMargins.filter(key=>Number.isFinite(frame[key])).map(key=>[key,frame[key]*factor]),
      }));

      // Read and validate the full selection before editing it.
      for(const {frame,disableAutoSize} of frameUpdates){
        if(disableAutoSize)frame.autoSizeSetting='AutoSizeNone';
      }
      // Only resize selected roots. PowerPoint transfers each group transform to its descendants.
      for(const {shape,width,height,left,top} of geometry){
        shape.width=width;
        shape.height=height;
        shape.left=left;
        shape.top=top;
      }
      for(const {frame,margins} of frameUpdates){
        for(const [key,margin] of margins)frame[key]=margin;
      }
      for(const {font,size} of fontUpdates)font.size=size;
      await context.sync();
      return shapes.length;
    });
    status(count?`${count}件を${percent}%にスケールしました。`:'100%：サイズは変わりません。','success');
  }

  async function readGeometry(context,geometric){
    const geometry=new Map();
    if(geometric.length){
      if(typeof JSZip==='undefined')throw new Error('図形判定用のファイルがありません。file-style-jszip.min.jsをアップしてください。');
      // Office.js does not expose the preset geometry of an existing shape.
      // Read the exported slide XML only; never import or replace the source shapes.
      const owners=geometric.map(shape=>({shape,slide:shape.getParentSlide()}));
      owners.forEach(o=>o.slide.load('id'));await context.sync();
      const groups=new Map();for(const o of owners){if(!groups.has(o.slide.id))groups.set(o.slide.id,{slide:o.slide,shapes:[]});groups.get(o.slide.id).shapes.push(o.shape);}
      const element=(node,name)=>Array.from(node.getElementsByTagName('*')).find(n=>n.localName===name);
      const child=(node,name)=>Array.from(node?.childNodes||[]).find(n=>n.nodeType===1&&n.localName===name);
      const sameBox=(record,shape)=>record.box&&['left','top','width','height'].every(k=>Number.isFinite(shape[k])&&Math.abs(record.box[k]-shape[k])<=0.15);
      for(const group of groups.values()){
        const exported=group.slide.exportAsBase64();await context.sync();
        const zip=await JSZip.loadAsync(exported.value,{base64:true});
        const files=Object.keys(zip.files).filter(p=>/^ppt\/slides\/slide\d+\.xml$/.test(p));
        if(files.length!==1)throw new Error('図形の種類を確認できませんでした。');
        const xml=new DOMParser().parseFromString(await zip.file(files[0]).async('string'),'application/xml');
        if(xml.getElementsByTagName('parsererror').length)throw new Error('図形情報を読み込めませんでした。');
        const tree=element(xml,'spTree');
        // Strict OOXML and exported decks can use different namespaces/names/IDs.
        // Use local names, then cross-check identity with unchanged geometry and stacking order.
        const nodes=tree?Array.from(tree.childNodes).filter(n=>n.nodeType===1&&['sp','pic','graphicFrame','grpSp','cxnSp','contentPart'].includes(n.localName)):[];
        const records=nodes.map((node,zOrder)=>{
          // A picture's crop shape belongs to p:pic/p:spPr. Ignore effects, source
          // image dimensions and any geometry inside an extension or nested group.
          const picture=node.localName==='pic',spPr=child(node,'spPr');
          const props=element(node,'cNvPr'),geom=child(spPr,'prstGeom'),transform=child(spPr,'xfrm');
          const off=transform&&element(transform,'off'),ext=transform&&element(transform,'ext');
          const box=off&&ext?{left:Number(off.getAttribute('x'))/12700,top:Number(off.getAttribute('y'))/12700,width:Number(ext.getAttribute('cx'))/12700,height:Number(ext.getAttribute('cy'))/12700}:null;
          const guides=Array.from(child(geom,'avLst')?.childNodes||[]).filter(n=>n.localName==='gd');
          const guide=guides.find(n=>n.getAttribute('name')==='adj');
          const formula=guide?.getAttribute('fmla')?.trim()||'';
          let adjustment=16667/100000; // roundRect default when the adjustment list is empty
          if(guide)adjustment=/^val\s+-?\d+(\.\d+)?$/.test(formula)?Number(formula.split(/\s+/)[1])/100000:NaN;
          if(picture&&guides.length&&(!guide||guides.length!==1))adjustment=NaN;
          const line=element(node,'ln');
          const flip=axis=>/^(1|true)$/.test(transform?.getAttribute(axis));
          const ends=['headEnd','tailEnd'].map(end=>line&&element(line,end)?.getAttribute('type'));
          return {id:props?.getAttribute('id'),name:props?.getAttribute('name'),picture,custom:!!child(spPr,'custGeom'),
            preset:(picture||['sp','cxnSp'].includes(node.localName))?geom?.getAttribute('prst'):null,
            flip:flip('flipH')!==flip('flipV'),arrows:ends.some(v=>v&&v!=='none'),cap:line?.getAttribute('cap'),
            join:line&&['round','bevel','miter'].find(kind=>element(line,kind)),inset:line?.getAttribute('algn')==='in',
            box,zOrder,rawRatio:adjustment,ratio:Math.max(0,Math.min(.5,adjustment))};
        });
        for(const shape of group.shapes){
          const sameKind=records.filter(r=>r.picture===(shape.type==='Image'));
          let candidates=sameKind.filter(r=>r.id===String(shape.id)&&(sameBox(r,shape)?r.name===shape.name||r.zOrder===shape.zOrderPosition:!r.box&&r.name===shape.name));
          if(candidates.length!==1)candidates=sameKind.filter(r=>r.name===shape.name&&sameBox(r,shape));
          if(candidates.length!==1)candidates=sameKind.filter(r=>sameBox(r,shape));
          if(candidates.length>1)candidates=candidates.filter(r=>r.zOrder===shape.zOrderPosition);
          if(candidates.length!==1)throw new Error('図形情報を照合できません。グループ内の図形は解除して再試行してください。');
          geometry.set(shape,candidates[0]);
        }
      }
    }
    return geometry;
  }
  async function roundedSelection(context,selected){
    if(!Office.context.requirements.isSetSupported('PowerPointApi','1.10'))throw new Error('角丸の操作にはPowerPointApi 1.10以上が必要です。');
    const shapes=selected??await selection(context);
    const targets=shapes.filter(s=>s.type==='GeometricShape'||s.type==='Image');
    targets.forEach(s=>s.load('id,name,width,height,left,top,rotation,zOrderPosition'));await context.sync();
    const geometry=await readGeometry(context,targets);
    const rounded=targets.filter(s=>geometry.get(s).preset==='roundRect');
    const rectangles=targets.filter(s=>s.type==='GeometricShape'&&geometry.get(s).preset==='rect');
    if(rounded.some(s=>!Number.isFinite(geometry.get(s).ratio)))throw new Error('角の半径を読み取れませんでした。');
    const adjustable=rounded.filter(s=>s.type==='GeometricShape');
    adjustable.forEach(s=>s.adjustments.load('count'));if(adjustable.length)await context.sync();
    if(adjustable.some(s=>s.adjustments.count!==1))throw new Error('対応していない角丸設定が含まれています。');
    return {shapes,rounded,rectangles,geometry};
  }
  async function radiusOf(context,shape,geometry){
      const {ratio,rawRatio,box}=geometry.get(shape);
      const picture=shape.type==='Image';
      // For pictures invert the XML conversion using the displayed crop frame.
      // Only geometric shapes need Office.js adjustment-unit calibration.
      const frame=picture&&box?box:shape,short=Math.min(frame.width,frame.height);
      if(!Number.isFinite(short)||short<=0)throw new Error('画像または図形の寸法を取得できません。');
      if(picture){
        if(!(ratio>0))throw new Error('この画像には角丸が設定されていません。');
        return {value:ratio*short,scale:1,mode:'radius',short};
      }
      const result=shape.adjustments.get(0);await context.sync();
      if(C.rounding(result.value)===null)throw new Error('角丸の設定を取得できません。');
      const scale=rawRatio>0?result.value/rawRatio:1;
      if(!Number.isFinite(scale)||scale<=0)throw new Error('丸みの調整値と半径を対応づけられません。');
      return {value:ratio*short,scale,mode:'radius'};
  }
  // Only infer a radius for a plain picture whose visible silhouette matches
  // four equal circular corners. Do not guess from RGB or the slide background.
  function transparentRadius(data,w,h){
    let peak=0;
    for(let i=3;i<data.length;i+=4)peak=Math.max(peak,data[i]);
    if(peak<64)return null;
    const threshold=peak/2,opaque=(x,y)=>data[(y*w+x)*4+3]>threshold;
    let l=w,t=h,r=-1,b=-1;
    for(let y=0;y<h;y++)for(let x=0;x<w;x++){
      if(!opaque(x,y))continue;
      l=Math.min(l,x);t=Math.min(t,y);r=Math.max(r,x);b=Math.max(b,y);
    }
    const width=r-l+1,height=b-t+1,limit=Math.min(width,height)/2;
    if(limit<12||opaque(l,t)||opaque(r,t)||opaque(l,b)||opaque(r,b))return null;
    // Each corner cuts out a square minus a quarter circle. Test all four
    // independently, then verify the silhouette against the fitted radius.
    const missing=[0,0,0,0];
    for(let y=t;y<=b;y++)for(let x=l;x<=r;x++){
      // Retain fractional coverage at antialiased edges.
      missing[Number(x-l>=width/2)+2*Number(y-t>=height/2)]+=1-data[(y*w+x)*4+3]/peak;
    }
    const radii=missing.map(area=>Math.sqrt(area/(1-Math.PI/4)));
    const radius=Math.min(limit,radii.reduce((a,b)=>a+b,0)/4);
    if(radius<7||radii.some(v=>Math.abs(v-radius)>Math.max(1.3,radius*.025)))return null;
    if(Math.abs(width-height)<3&&limit-radius<2)return null; // circle
    const tol=Math.min(2,radius*.12);
    for(let y=t;y<=b;y++)for(let x=l;x<=r;x++){
      const dx=Math.max(0,radius-Math.min(x-l,r-x)-.5);
      const dy=Math.max(0,radius-Math.min(y-t,b-y)-.5);
      const d2=dx*dx+dy*dy;
      if(opaque(x,y)?d2>(radius+tol)**2:d2<(radius-tol)**2)return null;
    }
    return radius;
  }
  async function pictureRadius(context,shape,record){
    const unsupported='画像の角丸を読み取れません。PowerPointで角丸四角形にトリミングした画像を選択してください。';
    if(record.custom||record.preset&&record.preset!=='rect'||shape.rotation%90||
        !(shape.width>0&&shape.height>0)||typeof shape.getImageAsBase64!=='function')throw new Error(unsupported);
    const box=shapeBounds(shape),scale=Math.min(8,1536/Math.max(box.width,box.height));
    const png=await nativePicture(context,box,scale);
    const ctx=pictureCanvas(box.width*scale,box.height*scale),{width,height}=ctx.canvas;
    try{
      await drawPicture(ctx,png,box,box.left,box.top,scale);
      const px=transparentRadius(ctx.getImageData(0,0,width,height).data,width,height);
      if(!px)throw new Error(unsupported);
      return {value:px/scale,scale:1,mode:'radius',estimated:true};
    }finally{ctx.canvas.width=ctx.canvas.height=1;}
  }
  async function captureRounding(){
    const captured=await PowerPoint.run(async context=>{
      const selected=await selection(context);
      if(selected.length!==1)throw new Error('角丸四角形または角丸の画像を1つだけ選択してください。');
      const {rounded,geometry}=await roundedSelection(context,selected);
      if(!rounded.length){
        if(selected[0].type==='Image')return pictureRadius(context,selected[0],geometry.get(selected[0]));
        throw new Error('角丸四角形または角丸の画像を選択してください。');
      }
      return radiusOf(context,rounded[0],geometry);
    });
    if(captured.estimated&&!await confirmAction('推定した半径を登録しますか？',
      '画像の透明な四隅から約 '+(captured.value*25.4/72).toFixed(2)+' mm と推定しました。','登録',true)){
      status('登録を中止しました。');return;
    }
    await refresh();
    // A previously applied radius was quantized to an integer OOXML adjustment.
    // Re-registering the resulting picture should keep the more precise preset.
    if(captured.short&&palette.roundings.some(item=>item.mode==='radius'&&item.value<=captured.short/2&&
      Math.round(item.value/captured.short*100000)===Math.round(captured.value/captured.short*100000))){
      status('登録済みです。','success');return;
    }
    await persist(C.add(palette,'roundings',captured.value,$('rounding-fields').hidden?'':$('rounding-name').value,{mode:'radius',scale:captured.scale}));
  }
  async function applyPaths(mode,distance=$('offset-mm').value){
    if(!window.FileStylePaths)throw new Error('file-style-paths.js を配置して開き直してください。');
    const mm=C.offset(distance);
    if(mode==='offset'){
      if(mm===null)throw new Error('距離は±0.01〜100 mmで指定してください。');
      $('offset-mm').value=String(mm);
    }
    const hide=mode==='outline'&&$('path-hide').checked;
    const result=await window.FileStylePaths.run({mode,mm,readGeometry,color:$('path-color').value,
      hide,status,download:$('path-download'),
      confirmWhole:()=>confirmAction('すべての文字に適用しますか？',
        'このテキストボックス全体に'+(mode==='offset'?'オフセットを適用します。':'アウトラインを追加します。')+
        (hide?'元の文字は非表示になります。':''),'全体に適用',true)});
    if(result.cancelled){status('');return;}
    const notes=[result.svg?'SVG '+result.svg+'件。':'',result.skipped?'対象外 '+result.skipped+'件。':'',result.warning].filter(Boolean);
    status(result.count+'件を追加。'+notes.join(' '),result.skipped||result.warning?'warning':'success');
  }
  async function applyRounding(item){
    if(item.mode!=='radius')throw new Error('旧設定には半径情報がありません。基準の角丸を再登録してください。');
    const radius=item.value;
    if(C.rounding(radius)===null)throw new Error('角丸の設定が不正です。');
    const result=await PowerPoint.run(async context=>{
      const shapes=await selection(context);
      if(shapes.some(shape=>shape.type==='Image'))return {convert:true};
      const {rounded,rectangles,geometry}=await roundedSelection(context,shapes);
      if(rectangles.length)return {convert:true};
      if(!rounded.length)throw new Error('画像または四角形を選択してください。');
      const values=rounded.map(shape=>{
        const short=Math.min(shape.width,shape.height);
        if(!Number.isFinite(short)||short<=0)throw new Error('図形の寸法を取得できません。');
        if(radius>short/2+1e-7)throw new Error('登録した半径が収まらない図形があります。小さい丸みを登録してください。変更は行っていません。');
        return {shape,short,current:shape.adjustments.get(0),ratio:geometry.get(shape).rawRatio};
      });await context.sync();
      const plans=values.map(o=>{
        const scale=o.ratio>0?o.current.value/o.ratio:item.scale;
        if(!Number.isFinite(scale)||scale<=0)throw new Error('丸みの調整値を計算できません。');
        return {shape:o.shape,value:Math.min(.5,radius/o.short)*scale};
      });
      plans.forEach(p=>p.shape.adjustments.set(0,p.value));await context.sync();
      return {count:rounded.length,skipped:shapes.length-rounded.length};
    });
    if(result.convert){await applyXml('round',radius);return;}
    status(`${result.count}件の角半径を統一。${result.skipped?` 対象外：${result.skipped}件。`:''}`,'success');
  }
  async function applyXml(kind,value){
    const replace=$('round-replace').checked;
    const result=await window.FileStyleXml.apply({kind,value},{replace,status,
      confirmReplace:()=>confirmAction('元のスライドを置換しますか？','変更後のコピーを検証してから元のスライドを削除します。リンクやアニメーションは引き継げない場合があります。','置換する')
    });
    if(result.cancelled){status('置換を中止しました。','success');return;}
    const skipped=result.skipped?` 対象外：${result.skipped}件。`:'';
    status(`${result.count}件を${replace?'反映':'変更済みコピーに反映'}。${result.slides}スライド。${skipped}リンクは引き継ぎ対象外です。`,'warning');
  }
  async function swapSelection(context){
    const p=context.presentation,slides=p.getSelectedSlides(),shapes=p.getSelectedShapes();
    slides.load('items/id');
    shapes.load('items/id,items/left,items/top,items/width,items/height');
    await context.sync();
    const items=shapes.items;
    if(slides.items.length!==1||items.length!==2||items[0].id===items[1].id)
      throw new Error('同じスライドでオブジェクトを2つ選択してください。');
    if(items.some(s=>![s.left,s.top,s.width,s.height].every(Number.isFinite)||s.width<0||s.height<0))
      throw new Error('位置やサイズを取得できないオブジェクトがあります。');
    return {slideId:slides.items[0].id,items};
  }
  const nearPoint=(a,b)=>Math.abs(a-b)<.01;
  const atPosition=(s,p)=>nearPoint(s.left,p.left)&&nearPoint(s.top,p.top);
  async function restoreSwap(slideId,plans){
    // A host can reject a locked object after moving its partner. Only undo our
    // own coordinates, and only while the same pair is still selected.
    return PowerPoint.run(async context=>{
      const current=await swapSelection(context);
      if(current.slideId!==slideId)return false;
      const pair=plans.map(p=>current.items.find(s=>s.id===p.id));
      const axes=['left','top'];
      if(pair.some((s,i)=>!s||!nearPoint(s.width,plans[i].width)||!nearPoint(s.height,plans[i].height)||
         axes.some(k=>!nearPoint(s[k],plans[i].from[k])&&!nearPoint(s[k],plans[i].to[k]))))return false;
      if(pair.every((s,i)=>atPosition(s,plans[i].from)))return true;
      pair.forEach((s,i)=>{
        for(const k of axes)if(!nearPoint(s[k],plans[i].from[k]))s[k]=plans[i].from[k];
        s.load('left,top');
      });
      await context.sync();
      return pair.every((s,i)=>atPosition(s,plans[i].from));
    });
  }
  async function swapPositions(){
    let pending=null;
    try{
      const moved=await PowerPoint.run(async context=>{
        const {slideId,items}=await swapSelection(context);
        // Snapshot both centers before assigning either proxy. No resizing,
        // reordering, ungrouping or slide export is needed.
        const plans=items.map((s,i)=>{
          const other=items[1-i];
          return {id:s.id,width:s.width,height:s.height,from:{left:s.left,top:s.top},
            to:{left:other.left+(other.width-s.width)/2,top:other.top+(other.height-s.height)/2}};
        });
        if(plans.every(p=>atPosition(p.from,p.to)))return false;
        pending={slideId,plans};
        items.forEach((s,i)=>{
          const {from,to}=plans[i];
          if(!nearPoint(from.left,to.left))s.left=to.left;
          if(!nearPoint(from.top,to.top))s.top=to.top;
          s.load('left,top');
        });
        await context.sync();
        if(!items.every((s,i)=>atPosition(s,plans[i].to)))throw new Error('位置を確認できません。');
        return true;
      });
      status(moved?'2つの位置を入れ替えました。':'中心位置が同じため、変更はありません。','success');
    }catch(e){
      if(!pending)throw e;
      const restored=await restoreSwap(pending.slideId,pending.plans).catch(()=>false);
      throw new Error(restored?'入れ替えできません。元の位置を維持しました。ロックを確認してください。':
        '入れ替えを完了できませんでした。2つの位置を確認してください。');
    }
  }
  async function arrangeImages(){
    if(!Office.context.requirements.isSetSupported('PowerPointApi','1.10'))throw new Error('PowerPointApi 1.10以上が必要です。');
    const cols=Number($('grid-cols').value),dx=Number($('grid-x').value)*72/25.4,dy=Number($('grid-y').value)*72/25.4;
    if(!Number.isInteger(cols)||cols<1||cols>100||![dx,dy].every(n=>Number.isFinite(n)&&n>=0))throw new Error('列数と間隔を確認してください。');
    const count=await PowerPoint.run(async context=>{
      const chosen=await selection(context),pics=chosen.filter(s=>s.type==='Image');
      if(pics.length<2||pics.length!==chosen.length)throw new Error('画像だけを2点以上選択してください。');
      const page=context.presentation.pageSetup;
      page.load('slideWidth,slideHeight');pics.forEach(p=>p.load('top,left,width,height,rotation'));await context.sync();
      if(pics.some(p=>p.rotation%360||!(p.width>0&&p.height>0)))throw new Error('回転のない画像を選んでください。');
      // Work in slide coordinates. Keep the selection's top-left where possible.
      const n=Math.min(cols,pics.length),rows=Math.ceil(pics.length/n);
      const pw=page.slideWidth,ph=page.slideHeight;
      const availableW=(pw-(n-1)*dx)/n,availableH=(ph-(rows-1)*dy)/rows;
      if(!(availableW>0&&availableH>0))throw new Error('間隔が広すぎます。列数や間隔を小さくしてください。');
      const w=Math.min(availableW,Math.max(...pics.map(p=>p.width)));
      const h=Math.min(availableH,Math.max(...pics.map(p=>p.height*w/p.width)));
      const x=Math.max(0,Math.min(...pics.map(p=>p.left),pw-n*w-(n-1)*dx));
      const y=Math.max(0,Math.min(...pics.map(p=>p.top),ph-rows*h-(rows-1)*dy));
      const sorted=pics.slice().sort((a,b)=>a.top-b.top||a.left-b.left);
      const plans=[];
      for(let row=0;row<rows;row++){
        const current=sorted.slice(row*n,row*n+n).sort((a,b)=>a.left-b.left);
        current.forEach((p,col)=>{
          const factor=Math.min(w/p.width,h/p.height),width=p.width*factor,height=p.height*factor;
          plans.push({p,width,height,left:x+col*(w+dx)+(w-width)/2,top:y+row*(h+dy)+(h-height)/2});
        });
      }
      if(plans.some(p=>![p.width,p.height,p.left,p.top].every(Number.isFinite)||p.width<.1||p.height<.1))throw new Error('配置できる大きさを確保できません。');
      for(const p of plans){p.p.width=p.width;p.p.height=p.height;p.p.left=p.left;p.p.top=p.top;}
      await context.sync();return pics.length;
    });
    status(count+'点を'+Math.min(cols,count)+'列に整列しました。','success');
  }
  async function coverSlide(){
    if(!Office.context.requirements.isSetSupported('PowerPointApi','1.10'))throw new Error('PowerPointApi 1.10以上が必要です。');
    const result=await window.FileStyleXml.apply({kind:'cover'},{status,
      confirmCopy:()=>confirmAction('画像を全面に配置しますか？','縦横比を保って中央でトリミングします。元のスライドを残し、変更したコピーを追加します。','コピーに適用')
    });
    if(result.cancelled){status('');return;}
    status('スライドのコピーに適用しました。リンクは引き継ぎ対象外です。','warning');
  }
  async function fitToSlide(inside=false){
    if(!Office.context.requirements.isSetSupported('PowerPointApi','1.10'))throw new Error('スライドサイズの取得にはPowerPointApi 1.10以上が必要です。');
    const result=await PowerPoint.run(async context=>{
      const page=context.presentation.pageSetup;page.load('slideWidth,slideHeight');
      const shapes=await selection(context);
      if(!Number.isFinite(page.slideWidth)||!Number.isFinite(page.slideHeight)||page.slideWidth<=0||page.slideHeight<=0)throw new Error('スライドサイズを取得できません。');
      const targets=shapes.filter(s=>['Image','GeometricShape','TextBox','Group'].includes(s.type));
      if(!targets.length)throw new Error('画像または図形を選択してください。');
      const plans=[];
      if(inside){
        targets.forEach(s=>s.load('width,height,rotation'));await context.sync();
        for(const s of targets){
          if(!(s.width>0&&s.height>0)||s.rotation%360)throw new Error('回転のない画像または図形を選択してください。');
          const f=Math.min(page.slideWidth/s.width,page.slideHeight/s.height);
          plans.push({s,width:s.width*f,height:s.height*f});
        }
      }else targets.forEach(s=>plans.push({s,width:page.slideWidth,height:page.slideHeight}));
      const frames=targets.filter(s=>['GeometricShape','TextBox'].includes(s.type)).map(s=>s.getTextFrameOrNullObject());
      frames.forEach(f=>f.load('hasText'));if(frames.length)await context.sync();
      frames.filter(f=>!f.isNullObject).forEach(f=>f.autoSizeSetting='AutoSizeNone');
      for(const {s,width,height} of plans){
        s.width=width;s.height=height;s.left=(page.slideWidth-width)/2;s.top=(page.slideHeight-height)/2;
      }
      await context.sync();return {count:targets.length,skipped:shapes.length-targets.length};
    });
    status(`${result.count}件を${inside?'スライド内に収めました':'スライド全面に合わせました'}。${result.skipped?` 対象外：${result.skipped}件。`:''}`,'success');
  }
  // Read-only picture export. Never use a slide crop: it might include other objects.
  const copyProps=['id','width','height','left','top','rotation','zOrderPosition'];
  const copyLimit=(w,h)=>Math.min(6,4096/Math.max(w,h),Math.sqrt(8000000/(w*h)));
  function pictureCanvas(w,h){
    const canvas=document.createElement('canvas');
    canvas.width=Math.max(1,Math.round(w));canvas.height=Math.max(1,Math.round(h));
    const ctx=canvas.getContext('2d');
    if(!ctx)throw new Error('画像を生成できません。選択範囲を小さくしてください。');
    return ctx;
  }
  async function canvasPng(ctx){
    const canvas=ctx.canvas;
    try{
      return await new Promise((resolve,reject)=>canvas.toBlob(blob=>blob?resolve(blob):
        reject(new Error('PNGを作成できません。選択範囲を小さくしてください。')),'image/png'));
    }finally{canvas.width=canvas.height=1;}
  }
  function pngBlob(value){
    if(!value)throw new Error('画像を生成できませんでした。');
    const base64=value.replace(/^data:image\/png;base64,/i,'').replace(/\s/g,'');
    let binary;
    try{binary=atob(base64);}catch(_){throw new Error('PNG画像を読み取れません。');}
    const bytes=new Uint8Array(binary.length);
    for(let i=0;i<binary.length;i++)bytes[i]=binary.charCodeAt(i);
    if([137,80,78,71,13,10,26,10].some((v,i)=>bytes[i]!==v))throw new Error('PNG画像を生成できませんでした。');
    return new Blob([bytes],{type:'image/png'});
  }
  function shapeBounds(s){
    if(![s.width,s.height,s.left,s.top,s.rotation,s.zOrderPosition].every(Number.isFinite)||s.width<0||s.height<0)
      throw new Error('選択したオブジェクトの位置を確認できません。');
    const a=s.rotation*Math.PI/180,c=Math.abs(Math.cos(a)),t=Math.abs(Math.sin(a));
    const width=Math.max(1,s.width*c+s.height*t),height=Math.max(1,s.width*t+s.height*c);
    return {s,width,height,left:s.left+(s.width-width)/2,top:s.top+(s.height-height)/2};
  }
  async function nativePicture(context,box,scale){
    const {s,width,height}=box;
    if(typeof s.getImageAsBase64!=='function')throw new Error('このオブジェクトを図にできません。');
    const options=width>=height?{width:Math.max(1,Math.round(width*scale))}:{height:Math.max(1,Math.round(height*scale))};
    let result;
    try{
      result=s.getImageAsBase64(options);
      await context.sync();
    }catch(_){throw new Error('選択したオブジェクトを画像にできません。選択を確認してください。');}
    return pngBlob(result.value);
  }
  async function drawPicture(ctx,blob,box,x,y,scale){
    const url=URL.createObjectURL(blob),image=new Image();
    try{
      await new Promise((ok,fail)=>{
        image.onload=ok;
        image.onerror=()=>fail(new Error('選択した画像を読み取れません。'));
        image.src=url;
      });
      const w=image.naturalWidth,h=image.naturalHeight;
      // Keep one scale factor for both axes, also for PNGs with extra margins.
      const k=scale*Math.min(box.width/w,box.height/h);
      const dw=w*k,dh=h*k;
      ctx.drawImage(image,(box.left-x+box.width/2)*scale-dw/2,(box.top-y+box.height/2)*scale-dh/2,dw,dh);
    }finally{image.removeAttribute('src');URL.revokeObjectURL(url);}
  }
  async function renderObjects(context,items){
    const boxes=items.map(shapeBounds).sort((a,b)=>a.s.zOrderPosition-b.s.zOrderPosition);
    const x=Math.min(...boxes.map(b=>b.left)),y=Math.min(...boxes.map(b=>b.top));
    const width=Math.max(...boxes.map(b=>b.left+b.width))-x;
    const height=Math.max(...boxes.map(b=>b.top+b.height))-y;
    const scale=copyLimit(width,height);
    if(boxes.length===1){
      const blob=await nativePicture(context,boxes[0],scale);
      return {blob,width,height};
    }
    const ctx=pictureCanvas(width*scale,height*scale);
    try{
      for(const [i,box] of boxes.entries()){
        status('図を作成中… '+(i+1)+' / '+boxes.length);
        const png=await nativePicture(context,box,scale);
        await drawPicture(ctx,png,box,x,y,scale);
      }
      return {blob:await canvasPng(ctx),width,height};
    }finally{ctx.canvas.width=ctx.canvas.height=1;}
  }

  // PowerPoint renders entire shapes. For a strict substring, paint only the
  // selected characters, without inserting a temporary text box or editing the source.
  async function selectedRuns(context,range,text){
    const keys=['name','size','bold','italic','color','underline','strikethrough'];
    const parts=[{range,text,start:0}];
    const runs=[];
    while(parts.length){
      const batch=parts.splice(0,128);
      for(const part of batch)part.range.font.load(keys.join(','));
      await context.sync();
      for(const part of batch){
        const f=part.range.font;
        if(keys.some(k=>f[k]===null)&&part.text.length>1){
          const chars=Array.from(part.text);
          if(chars.length>1){
            const n=chars.slice(0,Math.floor(chars.length/2)).join('').length;
            for(const [start,chunk] of [[part.start,part.text.slice(0,n)],[part.start+n,part.text.slice(n)]]){
              parts.push({range:range.getSubstring(start,chunk.length),start,text:chunk});
            }
            continue;
          }
        }
        if(!f.name||!(f.size>0)||!C.color(f.color))
          throw new Error('一部の文字の書式を取得できません。テキストボックスの外枠を選択してください。');
        const font=(f.italic?'italic ':'')+(f.bold?'bold ':'')+f.size+'px "'+
          f.name.replace(/["\\\r\n]/g,'')+'", sans-serif';
        runs.push({start:part.start,text:part.text,font,pt:f.size,color:C.color(f.color),
          underline:f.underline&&f.underline!=='None',strike:f.strikethrough});
      }
    }
    return runs.sort((a,b)=>a.start-b.start);
  }
  async function renderTextPart(context,range,text){
    if(!text.trim())throw new Error('表示する文字を選択してください。');
    const runs=await selectedRuns(context,range,text);
    const measure=pictureCanvas(1,1);
    const newLine=()=>({parts:[],width:0,ascent:0,descent:0});
    const lines=[newLine()];
    for(const run of runs){
      measure.font=run.font;
      for(const str of run.text.split(/(\r\n|[\r\n\v\u2028\u2029])/)){
        if(!str)continue;
        const line=lines[lines.length-1];
        if(/^[\r\n\v\u2028\u2029]/.test(str)){
          if(!line.parts.length)line.ascent=run.pt*1.15;
          lines.push(newLine());continue;
        }
        const m=measure.measureText(str);
        line.parts.push({run,str,x:line.width,width:m.width});
        line.width+=m.width;
        line.ascent=Math.max(line.ascent,run.pt*.95,m.actualBoundingBoxAscent||0);
        line.descent=Math.max(line.descent,run.pt*.25,m.actualBoundingBoxDescent||0);
      }
    }
    const pad=runs.reduce((m,r)=>Math.max(m,r.pt),0)*.25;
    const width=lines.reduce((m,l)=>Math.max(m,l.width),0)+2*pad;
    const height=lines.reduce((h,l)=>h+l.ascent+l.descent,2*pad);
    const scale=copyLimit(width,height),ctx=pictureCanvas(width*scale,height*scale);
    ctx.scale(scale,scale);
    let y=pad;
    for(const line of lines){
      y+=line.ascent;
      for(const {run,str,x,width:w} of line.parts){
        ctx.font=run.font;ctx.fillStyle=run.color;
        ctx.fillText(str,pad+x,y);
        if(run.underline)ctx.fillRect(pad+x,y+run.pt*.1,w,run.pt*.05);
        if(run.strike)ctx.fillRect(pad+x,y-run.pt*.32,w,run.pt*.05);
      }
      y+=line.descent;
    }
    return {blob:await canvasPng(ctx),width,height,part:true};
  }
  async function selectionPicture(context){
    if(!Office.context.requirements.isSetSupported('PowerPointApi','1.10'))
      throw new Error('図としてコピーにはPowerPointApi 1.10以上が必要です。');
    const p=context.presentation,slides=p.getSelectedSlides(),shapes=p.getSelectedShapes();
    const range=p.getSelectedTextRangeOrNullObject();
    slides.load('items/id');shapes.load(copyProps.map(k=>'items/'+k).join(','));
    range.load('text,start');await context.sync();
    if(slides.items.length!==1)throw new Error('スライドを1枚だけ選択してください。');
    const items=shapes.items.slice();
    if(!range.isNullObject&&items.length<=1){
      const frame=range.getParentTextFrame(),owner=frame.getParentShape(),all=frame.textRange;
      owner.load(copyProps.join(','));all.load('text');await context.sync();
      if(items.length&&items[0].id!==owner.id)throw new Error('文字を選び直してください。');
      const norm=t=>t.replace(/\r\n?|\v/g,'\n').replace(/\n$/,'');
      const text=range.text||'';
      if(text&&(range.start>0||norm(text)!==norm(all.text))){
        try{return await renderTextPart(context,range,text);}
        catch(err){
          if(err?.code)throw new Error('選択した文字の書式を読み取れません。テキストボックスの外枠を選択してください。');
          throw err;
        }
      }
      if(!items.length)items.push(owner);
    }
    if(!items.length)throw new Error('文字、図形、画像のいずれかを選択してください。');
    return renderObjects(context,items);
  }
  async function slidePicture(context){
    const slides=context.presentation.getSelectedSlides();slides.load('items');await context.sync();
    if(slides.items.length!==1)throw new Error('スライドを1枚だけ選択してください。');
    const result=slides.items[0].getImageAsBase64({width:2560});await context.sync();
    return {blob:pngBlob(result.value)};
  }
  function writePicture(png){
    if(typeof navigator==='undefined'||!navigator.clipboard||typeof navigator.clipboard.write!=='function'||typeof ClipboardItem==='undefined')throw new Error('画像コピー非対応');
    return navigator.clipboard.write([new ClipboardItem({'image/png':png})]);
  }
  let pendingPicture=null;
  function clearSlide(){
    if(slideUrl)URL.revokeObjectURL(slideUrl);
    slideUrl=null;pendingPicture=null;$('slide-fallback').hidden=true;
    $('selection-insert').hidden=true;
    $('slide-preview').removeAttribute('src');$('slide-download').removeAttribute('href');
  }
  function copiedPicture(info){
    const message=info.selection?'図としてコピーしました。':'画像をコピーしました。';
    status(message+'⌘Vで貼り付け。'+(info.part?' 部分選択は書式を再現して画像化しています。':''),'success');
  }
  async function copyPicture(selection){
    clearSlide();status('画像を生成中…');
    const rendered=PowerPoint.run(selection?selectionPicture:slidePicture);
    // WebKit can require write() before the first await in the button click.
    // Consume errors even if write() rejects before it reads the supplied promise.
    const png=rendered.then(info=>info.blob);
    png.catch(()=>{});
    let copied;
    try{copied=Promise.resolve(writePicture(png)).then(()=>true,()=>false);}catch(_){copied=Promise.resolve(false);}
    const info=await rendered;
    info.selection=selection;
    if(await copied){copiedPicture(info);return;}
    pendingPicture=info;slideUrl=URL.createObjectURL(info.blob);
    $('copy-title').textContent=selection?'選択範囲を図としてコピー':'スライドを画像コピー';
    const preview=$('slide-preview');
    preview.src=slideUrl;preview.alt=selection?'選択範囲のPNG':'選択スライドのPNG';
    preview.className=selection?'selection-image':'';
    $('slide-download').href=slideUrl;
    $('slide-download').download=(selection?'selection-':'slide-')+Date.now()+'.png';
    $('selection-insert').hidden=!(selection&&Office.CoercionType?.Image&&Office.context.document.setSelectedDataAsync&&Office.context.requirements.isSetSupported('ImageCoercion','1.1'));
    $('slide-fallback').hidden=false;$('workspace').scrollTop=0;
    status($('selection-insert').hidden?'直接コピーできません。再コピー・右クリック・PNG保存をお試しください。':
      '直接コピーできません。「このスライドに挿入」も使えます。','warning');
  }
  async function retrySlide(){
    const info=pendingPicture;
    if(!info)return;
    try{await writePicture(Promise.resolve(info.blob));clearSlide();copiedPicture(info);}
    catch(_){status('画像の右クリックまたはPNG保存を利用してください。','warning');}
  }
  async function insertPicture(){
    // Only a separate, explicit user click can add a picture to the presentation.
    const info=pendingPicture;
    if(!info?.selection)return;
    const base64=await new Promise((ok,fail)=>{
      const reader=new FileReader();
      reader.onload=()=>ok(reader.result.split(',')[1]);
      reader.onerror=()=>fail(new Error('画像を読み取れません。PNG保存をお試しください。'));
      reader.readAsDataURL(info.blob);
    });
    const options=await PowerPoint.run(async context=>{
      const p=context.presentation,slides=p.getSelectedSlides(),page=p.pageSetup;
      slides.load('items/id');page.load('slideWidth,slideHeight');
      await context.sync();
      if(slides.items.length!==1)throw new Error('挿入先のスライドを1枚選択してください。');
      const w=page.slideWidth,h=page.slideHeight;
      const k=Math.min(1,w/info.width,h/info.height);
      const width=info.width*k,height=info.height*k;
      if(!(width>0&&height>0))throw new Error('スライドサイズを取得できません。');
      // Explicit coordinates and clearing the selection avoid replacing a selected placeholder.
      slides.items[0].setSelectedShapes([]);await context.sync();
      return {coercionType:Office.CoercionType.Image,imageLeft:Math.max(0,(w-width)/2),
        imageTop:Math.max(0,(h-height)/2),imageWidth:width};
    });
    const response=await new Promise(resolve=>Office.context.document.setSelectedDataAsync(base64,options,resolve));
    if(response.status!==Office.AsyncResultStatus.Succeeded)throw new Error('挿入できません。PNG保存をお試しください。');
    clearSlide();status('スライド中央に図を追加しました。','success');
  }
  document.addEventListener('DOMContentLoaded',()=>{
    bindUI();
    if(!window.FileStyleAudit||!window.Office){status('読み込みに失敗しました。アドインを開き直してください。','error');return;}
    audit=window.FileStyleAudit.create({status,action});
    if(window.FileStyleReview)review=window.FileStyleReview.create({status,action,getPalette:()=>palette,register});
    else{
      $('review-scan').setAttribute('data-boundary','');
      $('review-summary').textContent='file-style-review.js を読み込めません。更新ファイルを確認してください。';
    }
    $('fit-to-slide').addEventListener('click',()=>action(fitToSlide));
    $('save-offset').addEventListener('click',()=>action(()=>register('offsets',$('offset-mm').value,'')));
    $('offset-form').addEventListener('submit',e=>{e.preventDefault();action(()=>applyPaths('offset'));});
    $('path-outline').addEventListener('click',()=>action(()=>applyPaths('outline')));
    $('capture-rounding').addEventListener('click',()=>action(captureRounding));
    $('selection-copy').addEventListener('click',()=>action(()=>copyPicture(true)));
    $('slide-copy').addEventListener('click',()=>action(()=>copyPicture(false)));
    $('selection-insert').addEventListener('click',()=>action(insertPicture));
    $('slide-retry').addEventListener('click',()=>action(retrySlide));
    $('picker').addEventListener('input',()=>{$('hex').value=$('picker').value.toUpperCase();});
    $('hex').addEventListener('input',()=>{const color=C.color($('hex').value);if(color)$('picker').value=color;});
    $('color-form').addEventListener('submit',e=>{e.preventDefault();action(()=>register('colors',$('hex').value,$('color-name').value));});
    $('size-form').addEventListener('submit',e=>{e.preventDefault();action(()=>register('sizes',$('font-size').value,''));});
    $('dimension-form').addEventListener('submit',e=>{e.preventDefault();action(()=>register('dimensions',$('dimension-value').value,''));});
    $('scale-form').addEventListener('submit',e=>{e.preventDefault();action(()=>scaleSelection($('scale-percent').value));});
    $('capture-color').addEventListener('click',()=>action(()=>capture('colors')));
    $('clear-fill').addEventListener('click',()=>action(()=>applyStyle('colors',null,'fill')));
    $('clear-line').addEventListener('click',()=>action(()=>applyStyle('colors',null,'line')));
    $('capture-font').addEventListener('click',()=>action(()=>capture('fonts')));
    $('capture-size').addEventListener('click',()=>action(()=>capture('sizes')));
    $('reload').addEventListener('click',()=>action(async()=>{await refresh();status('このファイルの登録情報を読み込みました。','success');}));
    $('export-styles').addEventListener('click',()=>action(exportStyles));
    $('import-styles').addEventListener('click',()=>{if(ready&&!busy)$('import-file').click();});
    $('import-file').addEventListener('change',()=>{
      const file=$('import-file').files[0];$('import-file').value='';
      if(!file)return;
      action(async()=>{if(file.size>C.transferLimit)throw new Error('設定ファイルは256 KB以内で読み込んでください。');await importText(await file.text());});
    });
    $('import-text').addEventListener('click',()=>action(()=>importText($('import-json').value)));
    window.addEventListener('unload',()=>{if(exportUrl)URL.revokeObjectURL(exportUrl);if(slideUrl)URL.revokeObjectURL(slideUrl);});
    Office.onReady(async info=>{
      try{
        if(info.host!==Office.HostType.PowerPoint)throw new Error('PowerPointのアドインとして開いてください。');
        if(!Office.context.requirements.isSetSupported('PowerPointApi','1.8'))throw new Error('PowerPointApi 1.8以上が必要です。');
        palette=C.clean(Office.context.document.settings.get(C.key));ready=true;render();
        status('');
        Office.context.document.settings.addHandlerAsync(Office.EventType.SettingsChanged,()=>{if(busy)needsRefresh=true;else action(refresh);},result=>{if(result.status!==Office.AsyncResultStatus.Succeeded)console.info('SettingsChanged unavailable; manual refresh supported.');});
      }catch(e){status(e.message,'error');}
    }).catch(e=>status(e.message,'error'));
  });
})();
