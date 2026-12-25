(function(root){
  'use strict';
  const key='fileStyle.palette.v1', limit=65536, warning=32768;
  function color(value){
    if(typeof value!=='string') return null;
    let s=value.trim(); if(!s.startsWith('#')) s='#'+s;
    if(/^#[0-9a-f]{3}$/i.test(s)) s='#'+s.slice(1).split('').map(c=>c+c).join('');
    return /^#[0-9a-f]{6}$/i.test(s)?s.toUpperCase():null;
  }
  // Keep only the formatting, never the selected text or the presentation contents.
  function textStyle(input,label){
    const name=typeof input?.name==='string'?input.name.trim():'';
    const pt=size(input?.size),hex=color(input?.color);
    if(!name||name.length>120||pt===null||!hex)throw new Error('フォント・サイズ・色が同じ文字を選択してください。');
    const title=typeof label==='string'?label.trim():'';
    if(!title||title.length>60)throw new Error('文字スタイル名は1〜60文字で指定してください。');
    return {value:JSON.stringify([name.toLowerCase(),pt,hex,title]),label:title,name,size:pt,color:hex};
  }
  function clean(raw){
    if(raw==null) return {version:1,colors:[],fonts:[],sizes:[],dimensions:[],roundings:[],offsets:[],lineSpacings:[],textStyles:[]};
    if(raw.version!==1||!Array.isArray(raw.colors)||!Array.isArray(raw.fonts)) throw new Error('保存データの形式が異なります。登録内容を保護するため変更を停止しました。');
    if(raw.sizes!==undefined&&!Array.isArray(raw.sizes))throw new Error('保存したサイズ情報の形式が異なります。');
    if(raw.dimensions!==undefined&&!Array.isArray(raw.dimensions))throw new Error("保存した寸法情報の形式が異なります。");
    if(raw.roundings!==undefined&&!Array.isArray(raw.roundings))throw new Error("保存した角丸情報の形式が異なります。");
    if(raw.offsets!==undefined&&!Array.isArray(raw.offsets))throw new Error('保存したオフセット情報が不正です。');
    if(raw.lineSpacings!==undefined&&!Array.isArray(raw.lineSpacings))throw new Error("保存した行間情報が不正です。");
    const result={version:1,colors:[],fonts:[],sizes:[],dimensions:[],roundings:[],offsets:[],lineSpacings:[],textStyles:[]};
    if(raw.textStyles!==undefined&&!Array.isArray(raw.textStyles))throw new Error('文字スタイルの形式が不正です。');
    for(const item of raw.textStyles||[]){
      const style=textStyle(item,item?.label);
      if(!result.textStyles.some(x=>x.value===style.value))result.textStyles.push(style);
    }
    for(const item of raw.colors){const value=color(item.value);if(value&&!result.colors.some(x=>x.value===value)) result.colors.push({value,label:String(item.label||value).slice(0,60)});}
    for(const item of raw.fonts){const value=String(item.value||'').trim().slice(0,120);if(value&&!result.fonts.some(x=>x.value.toLowerCase()===value.toLowerCase())) result.fonts.push({value,label:String(item.label||value).slice(0,60)});}
    for(const item of raw.sizes||[]){const value=size(item.value);if(value!==null&&!result.sizes.some(x=>x.value===value))result.sizes.push({value,label:String(item.label||`${value} pt`).slice(0,60)});}
    for(const item of raw.dimensions||[]){const value=dimension(item.value);if(value!==null&&!result.dimensions.some(x=>x.value===value))result.dimensions.push({value,label:String(item.label||`${value} cm`).slice(0,60)});}
    for(const item of raw.roundings||[]){
      const value=rounding(item.value),mode=item.mode||'ratio';
      if(!['ratio','radius'].includes(mode))throw new Error('保存した角丸情報の形式が異なります。');
      const scale=item.scale===undefined?1:item.scale;
      if(mode==='radius'&&(!Number.isFinite(scale)||scale<=0))throw new Error('保存した角丸情報の形式が異なります。');
      if(value!==null&&!result.roundings.some(x=>x.value===value&&x.mode===mode))result.roundings.push({value,label:String(item.label||`丸み ${result.roundings.length+1}`).slice(0,60),mode,...(mode==='radius'?{scale}:{})});
    }
    for(const item of raw.offsets||[]){
      const value=offset(item?.value);
      if(value===null)throw new Error('保存したオフセット情報が不正です。');
      if(!result.offsets.some(x=>x.value===value))result.offsets.push({value,label:value+' mm'});
    }
    for(const item of raw.lineSpacings||[]){const value=lineSpacing(item.value);if(value!==null&&!result.lineSpacings.some(x=>x.value===value))result.lineSpacings.push({value,label:String(item.label||`${value}倍`).slice(0,60)});}
    return result;
  }
  function offset(value){
    if(typeof value!=='number'&&(typeof value!=='string'||!/^[-+]?(?:\d+\.?\d*|\.\d+)$/.test(value.trim())))return null;
    const n=Number(value);
    return Number.isFinite(n)&&Math.abs(n)>=.01&&Math.abs(n)<=100?Math.round(n*1000)/1000:null;
  }
  function lineSpacing(value){
    if(typeof value!=="number"&&typeof value!=="string")return null;
    if(typeof value==="string"&&!/^\d+(\.\d+)?$/.test(value.trim()))return null;
    const n=Number(value);return Number.isFinite(n)&&n>=.1&&n<=10?n:null;
  }
  function rounding(value){return typeof value==="number"&&Number.isFinite(value)&&value>=0?value:null;}
  function dimension(value){
    if(typeof value!=="number"&&typeof value!=="string")return null;
    if(typeof value==="string"&&!/^\d+(\.\d+)?$/.test(value.trim()))return null;
    const n=Number(value);return Number.isFinite(n)&&n>=0.01&&n<=100?n:null;
  }
  function size(value){
    if(typeof value!=='number'&&typeof value!=='string')return null;
    if(typeof value==='string'&&!/^\d+(\.\d+)?$/.test(value.trim()))return null;
    const n=Number(value);return Number.isFinite(n)&&n>=1&&n<=400?n:null;
  }
  function bytes(data){return new TextEncoder().encode(JSON.stringify(data)).length;}
  function add(data,kind,value,label,roundingOptions){
    const next=clean(data);
    if(kind==='textStyles'){
      const style=textStyle(value,label);
      if(next.textStyles.some(x=>x.value===style.value))return next;
      if(next.textStyles.some(x=>x.label===style.label))throw new Error('同じ名前の文字スタイルがあります。別の名前で登録してください。');
      next.textStyles.push(style);
      if(bytes(next)>limit)throw new Error('登録データが64 KBを超えるため保存できません。');
      return next;
    }
    if(kind==='colors'){value=color(value);if(!value) throw new Error('カラーコードは #2155CD のような6桁で入力してください。');}
    else if(kind==='fonts'){value=String(value||'').trim();if(!value||value.length>120) throw new Error('フォント名を120文字以内で入力してください。');}
    else if(kind==='sizes'){value=size(value);if(value===null)throw new Error('フォントサイズを1〜400 ptの数値で入力してください。');}
    else if(kind==='dimensions'){value=dimension(value);if(value===null)throw new Error('寸法を0.01〜100 cmの数値で入力してください。');}
    else if(kind==='roundings'){value=rounding(value);if(value===null)throw new Error('角丸の調整値が不正です。');}
    else if(kind==='offsets'){value=offset(value);if(value===null)throw new Error('距離は±0.01〜100 mmで指定してください。');label=value+' mm';}
    else if(kind==='lineSpacings'){value=lineSpacing(value);if(value===null)throw new Error('行間を0.1〜10倍で入力してください。');}
    else throw new Error('登録種別が不正です。');
    const mode=roundingOptions?.mode||'ratio',scale=roundingOptions?.scale===undefined?1:roundingOptions.scale;
    if(kind==='roundings'&&(!['ratio','radius'].includes(mode)||!Number.isFinite(scale)||scale<=0))throw new Error('角丸の登録情報が不正です。');
    if(next[kind].some(x=>String(x.value).toLowerCase()===String(value).toLowerCase()&&(kind!=='roundings'||x.mode===mode))) return next;
    next[kind].push({value,label:String(label||(kind==='sizes'?`${value} pt`:kind==='dimensions'?`${value} cm`:kind==='roundings'?`丸み ${next.roundings.length+1}`:kind==='lineSpacings'?`${value}倍`:value)).trim().slice(0,60)||String(value),...(kind==='roundings'?{mode,...(mode==='radius'?{scale}:{})}:{})});
    if(bytes(next)>limit) throw new Error('登録データが64 KBを超えるため保存を停止しました。不要な登録を削除してください。');
    return next;
  }
  const transferLimit=262144;
  function exportStyles(data){
    const palette=clean(data);
    return JSON.stringify({format:'FILE-STYLE',formatVersion:palette.offsets.length?4:palette.textStyles.length?3:palette.roundings.some(x=>x.mode==='radius')||palette.lineSpacings.length?2:1,palette},null,2);
  }
  function parseStyles(text){
    if(typeof text!=='string'||new TextEncoder().encode(text).length>transferLimit)throw new Error('設定ファイルは256 KB以内で読み込んでください。');
    let raw;
    try{raw=JSON.parse(text.replace(/^\uFEFF/,''));}catch(_){throw new Error('設定ファイルを読み込めません。Style Kitから書き出したJSONファイルを選んでください。');}
    if(!raw||raw.format!=='FILE-STYLE'||![1,2,3,4].includes(raw.formatVersion))throw new Error('Style Kitの設定ファイルではないか、未対応のバージョンです。');
    const data=raw.palette;
    if(!data||data.version!==1||!Array.isArray(data.colors)||!Array.isArray(data.fonts)||!Array.isArray(data.sizes))throw new Error('設定ファイルの登録情報が不正です。');
    if(data.dimensions!==undefined&&!Array.isArray(data.dimensions))throw new Error('設定ファイルの寸法情報が不正です。');
    if(data.roundings!==undefined&&!Array.isArray(data.roundings))throw new Error('設定ファイルの角丸情報が不正です。');
    if(data.offsets!==undefined&&!Array.isArray(data.offsets))throw new Error('設定ファイルのオフセットが不正です。');
    if(data.lineSpacings!==undefined&&!Array.isArray(data.lineSpacings))throw new Error('設定ファイルの行間が不正です。');
    for(const kind of ['colors','fonts','sizes','dimensions','roundings','offsets','lineSpacings'])for(const item of data[kind]||[]){
      if(!item||typeof item!=='object'||Array.isArray(item)||typeof item.label!=='string'||item.label.length>60)throw new Error('設定ファイルに不正な登録項目があります。');
      if(kind==='colors'&&!color(item.value))throw new Error('設定ファイルに不正なカラーコードがあります。');
      if(kind==='fonts'&&(typeof item.value!=='string'||!item.value.trim()||item.value.length>120))throw new Error('設定ファイルに不正なフォント名があります。');
      if(kind==='roundings'&&rounding(item.value)===null)throw new Error('設定ファイルに不正な角丸情報があります。');
      if(kind==='roundings'&&item.mode!==undefined&&!['ratio','radius'].includes(item.mode))throw new Error('設定ファイルに不正な角丸方式があります。');
      if(kind==='roundings'&&item.scale!==undefined&&(!Number.isFinite(item.scale)||item.scale<=0))throw new Error('設定ファイルに不正な角丸倍率があります。');
      if(kind==='dimensions'&&dimension(item.value)===null)throw new Error('設定ファイルに不正な寸法があります。');
      if(kind==='offsets'&&offset(item.value)===null)throw new Error('設定ファイルのオフセットが不正です。');
      if(kind==='lineSpacings'&&lineSpacing(item.value)===null)throw new Error('設定ファイルの行間が不正です。');
      if(kind==='sizes'&&size(item.value)===null)throw new Error('設定ファイルに不正なサイズがあります。');
    }
    const result=clean(data);
    if(bytes(result)>limit)throw new Error('登録データが64 KBを超えているため読み込めません。');
    return result;
  }
  function mergeStyles(existing,incoming){
    let merged=clean(existing);const before={colors:merged.colors.length,fonts:merged.fonts.length,sizes:merged.sizes.length,dimensions:merged.dimensions.length,roundings:merged.roundings.length,offsets:merged.offsets.length,lineSpacings:merged.lineSpacings.length};
    for(const kind of ['colors','fonts','sizes','dimensions','roundings','offsets','lineSpacings'])for(const item of incoming[kind]||[])merged=add(merged,kind,item.value,item.label,kind==='roundings'?{mode:item.mode||'ratio',scale:item.scale}:undefined);
    for(const item of incoming.textStyles||[]){
      const style=textStyle(item,item.label);
      if(merged.textStyles.some(x=>x.name.toLowerCase()===style.name.toLowerCase()&&x.color===style.color&&x.size===style.size&&(x.label===style.label||x.label.startsWith(style.label.slice(0,51)+' ('))))continue;
      let label=style.label,n=2;
      while(merged.textStyles.some(x=>x.label===label))label=style.label.slice(0,51)+' ('+(n++)+')';
      merged=add(merged,'textStyles',style,label);
    }
    const added={textStyles:merged.textStyles.length-(existing.textStyles||[]).length};for(const kind of ['colors','fonts','sizes','dimensions','roundings','offsets','lineSpacings'])added[kind]=merged[kind].length-before[kind];
    return {palette:merged,added};
  }
  const api={textStyle,key,limit,warning,color,size,dimension,rounding,offset,lineSpacing,clean,bytes,add,transferLimit,exportStyles,parseStyles,mergeStyles};
  if(typeof module!=='undefined'&&module.exports) module.exports=api;
  root.FileStyleCore=api;
})(typeof window!=='undefined'?window:globalThis);
