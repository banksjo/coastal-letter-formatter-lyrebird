(function(window){
'use strict';
function status(s){document.getElementById('status').textContent=s;}
window.formatCoastalLetter=function(){
 var btn=document.getElementById('formatBtn'); btn.disabled=true; status('Formatting…');
 var watchdog=setTimeout(function(){btn.disabled=false;status('ERROR: Editor did not return a result. Check document before retrying.');},15000);
 try {
 window.Asc.plugin.callCommand(function(){
 try{
 var C={font:'Arial',body:22,heading:24,green:'#066C6B',before:270,impressionBefore:390,indent:240,line:252,historyBefore:230,closingBefore:0};
 var doc=Api.GetDocument(), ps=doc.GetAllParagraphs(), start=-1,end=-1,i;
 function raw(p,numbering){return p.GetText({Numbering:numbering,Math:true,NewLineSeparator:'\n',TabSymbol:'\t'})||'';}
 function txt(p){return raw(p,false).trim();}
 function norm(t){return t.replace(/^\*\*|\*\*$/g,'').replace(/:\s*$/,'').replace(/\s+/g,' ').trim().toUpperCase();}
 var heads=['ASSESSMENT / KEY ISSUES','BACKGROUND MEDICAL HISTORY','MEDICATIONS','ADVERSE DRUG REACTIONS','INVESTIGATIONS','EXAMINATION','SMOKING STATUS','OCCUPATION / EXPOSURES','FAMILY HISTORY','SOCIAL HISTORY','CLINICAL IMPRESSION','PLAN','FOLLOW-UP','CLINICAL HISTORY'];
 function head(t){var h=norm(t).replace(/\s*\/\s*/g,' / '), aliases={'ASSESSMENT':'ASSESSMENT / KEY ISSUES','KEY ISSUES':'ASSESSMENT / KEY ISSUES','ADR':'ADVERSE DRUG REACTIONS','FOLLOW UP':'FOLLOW-UP','MEDICAL HISTORY':'BACKGROUND MEDICAL HISTORY','ADVERSE DRUG REACTION':'ADVERSE DRUG REACTIONS','ADVERSE DRUG REACTIONS & ALLERGIES':'ADVERSE DRUG REACTIONS','ADVERSE DRUG REACTIONS AND ALLERGIES':'ADVERSE DRUG REACTIONS','ALLERGIES AND ADVERSE DRUG REACTIONS':'ADVERSE DRUG REACTIONS','ALLERGIES & ADVERSE DRUG REACTIONS':'ADVERSE DRUG REACTIONS','MEDICAL AND SURGICAL DIAGNOSES':'BACKGROUND MEDICAL HISTORY','ALLERGIES':'ADVERSE DRUG REACTIONS','OCCUPATIONAL HISTORY':'OCCUPATION / EXPOSURES','OCCUPATION AND EXPOSURES':'OCCUPATION / EXPOSURES','FOLLOWUP':'FOLLOW-UP','HISTORY OF PRESENTING COMPLAINT':'CLINICAL HISTORY','HISTORY OF PRESENTING ILLNESS':'CLINICAL HISTORY'};h=aliases[h]||h;return heads.indexOf(h)>=0?h:'';}
 function empty(t){return /^(not discussed|not documented|not available|not provided|n\/?a|no information provided)\.?$/i.test(t);}
 for(i=0;i<ps.length;i++){var t=txt(ps[i]);if(start<0&&/^Dear\b/i.test(t)){start=i;continue;}if(start>=0&&/^(Yours\s+(sincerely|faithfully)|Kind regards|Best regards)\b/i.test(t)){end=i;break;}}
 if(start<0||end<=start+1)return 'ERROR: Cannot locate clinical body boundaries. No changes made.';
 var rows=[],mode='',removed=0;
 for(i=start+1;i<end;i++){
  var p=ps[i],t=txt(p),h=head(t);rows.push({p:p,t:t,h:h,drop:!t,kind:'body'});
 }
 // Only delete headings with no content or an isolated placeholder. Never delete narrative.
 for(i=0;i<rows.length;i++)if(rows[i].h){var j=i+1;while(j<rows.length&&!rows[j].t)j++;if(j===rows.length||rows[j].h){rows[i].drop=true;}else if(empty(rows[j].t)){var k=j+1;while(k<rows.length&&!rows[k].t)k++;if(k===rows.length||rows[k].h){rows[i].drop=true;rows[j].drop=true;}}}
 // Move the complete Assessment block immediately before Plan, preserving all other sections.
 var slots=rows.map(function(x){return x.p;}), reordered=false;
 var aa=[],pp=[];for(i=0;i<rows.length;i++){if(!rows[i].drop&&rows[i].h==='ASSESSMENT / KEY ISSUES')aa.push(i);if(!rows[i].drop&&rows[i].h==='PLAN')pp.push(i);}
 if(aa.length>1||pp.length>1)return 'ERROR: Duplicate Assessment or Plan headings; no changes made.';
 if(aa.length===1&&pp.length===1){var a=aa[0],b=a+1;while(b<rows.length&&!rows[b].h)b++;if(b!==pp[0]){var block=rows.splice(a,b-a);var dest=rows.findIndex(function(x){return !x.drop&&x.h==='PLAN';});rows.splice.apply(rows,[dest,0].concat(block));reordered=true;}}
 // Move an explicitly marked clinical history after investigations. Never guess at block boundaries.
 var hh=[],ii=[];for(i=0;i<rows.length;i++){if(!rows[i].drop&&rows[i].h==='CLINICAL HISTORY')hh.push(i);if(!rows[i].drop&&rows[i].h==='INVESTIGATIONS')ii.push(i);}
 if(hh.length>1||ii.length>1)return 'ERROR: Duplicate clinical history or investigations headings; no changes made.';
 if(hh.length===1&&ii.length===1&&hh[0]<ii[0]){var hs=hh[0],he=hs+1;while(he<rows.length&&!rows[he].h)he++;var ie=ii[0]+1;while(ie<rows.length&&!rows[ie].h)ie++;var historyBlock=rows.splice(hs,he-hs);rows.splice.apply(rows,[ie-(he-hs),0].concat(historyBlock));reordered=true;}
 var count=0, historyStarted=false, preambleContent=0;
 for(i=0;i<rows.length;i++){
  var r=rows[i];if(r.drop)continue;
  if(r.h){mode=r.h;count=0;r.kind='heading';r.out=r.h==='ADVERSE DRUG REACTIONS'?'ADVERSE DRUG REACTIONS & ALLERGIES:':r.h; if(r.h==='CLINICAL HISTORY'){r.kind='gap';r.out='';}continue;}
  var t=r.t, visible=raw(r.p,true).trim(), m=t.match(/^(?:\*\*)?(\d+)[.)]\s+(.+)$/), native=visible!==t&&/^\d+[.)]\s/.test(visible);
  if(mode==='BACKGROUND MEDICAL HISTORY'&&(m||native||/^[–—•-]\s+/.test(t)||visible!==t&&/^[–—•-]\s/.test(visible))){
   count++;r.kind='medical';var mc=m?m[2]:t.replace(/^[–—•-]\s+/,'');mc=mc.replace(/^\*\*|\*\*$/g,'');r.out=count+'. '+mc;
   var md=r.out.search(/\s[–—-]\s/);if(md>0)r.split=md;
  }else if((mode==='ASSESSMENT / KEY ISSUES'||mode==='PLAN')&&(m||native)){
   count++;r.kind=mode==='PLAN'?'plan':'diagnosis';var content=m?m[2]:t;content=content.replace(/^(?:\d+[.)]\s+)+/,'').replace(/^\*\*|\*\*$/g,'');r.out=count+'. '+content;
   if(r.kind==='diagnosis'){var k=r.out.indexOf(' — ');if(k<0)k=r.out.indexOf(' – ');if(k>0){r.split=k;r.suffix=r.out.slice(k+3).trim();}}
  }else if(mode!=='INVESTIGATIONS'&&/^[–—•-]\s+/.test(t)){r.kind='sub';r.out=t.replace(/^[–—•-]\s+/,'– ');}
  else {r.out=t;if(mode==='ASSESSMENT / KEY ISSUES'||mode==='PLAN')mode='';
   if(mode==='INVESTIGATIONS'&&(/^\*[^*]+\*$/.test(t)||/^(?:(?:previous|prior|baseline|repeat|serial|current|follow-up|complex|diagnostic|ambulatory|in-lab|home|postural)\s+)*(?:RFTs?\b|PFTs?\b|lung function\b|PSG|CT\b|chest CT\b|HRCT\b|CTPA\b|CXR\b|PET\b|MRI\b|spirometry|blood tests?|ABG\b|VBG\b|6MWT\b|echocardiogram|ECG\b|bronchoscopy|EBUS\b|pathology|sputum|sleep study|polysomnography|(?:CPAP|APAP|PAP|NIV|ASV|BPAP|VAuto)\s+(?:download|titration)|MSLT\b|MWT\b|actigraphy|oximetry)/i.test(t)&&/\s[–—-]\s/.test(t))){r.kind='investigation';r.out=t.replace(/^\*|\*$/g,'');}
  }
 }
 // New reference: one bullet per investigation, bold italic label, regular results.
 // Accept short test labels without requiring provider/date or a known test name.
 // Keep the legacy name guard for ambiguous two-paragraph entries.
 function stripMarker(t){return t.replace(/^\s*(?:[•·▪]\s*|[-–—]\s+)/,'').replace(/^\*+|\*+$/g,'');}
 function inlineTest(t){
  var m=t.match(/^((?:[^():\n]|\([^()\n]*\))+?):\s*(.+)$/);
  if(!m)return null;
  var name=m[1].trim().replace(/\s*\([^()]*\)\s*$/,'').trim();
  if(!name||name.length>100||!/[a-zA-Z]/.test(name)||/[;!?]|\.\s/.test(name))return null;
  if(!invName(name)&&(/^(?:I|we|he|she|they|the patient|patient|history|clinical history|plan|impression|assessment|examination|medications|follow-up|recommendations|note|symptoms)\b/i.test(name)||name.split(/\s+/).length>10))return null;
  return m;
 }
 function invName(t){return /^(?:(?:previous|prior|baseline|repeat|serial|current|follow-up|complex|diagnostic|ambulatory|in-lab|home|postural)\s+)*(?:RFTs?\b|PFTs?\b|lung function\b|PSG|CT\b|chest CT\b|HRCT\b|CTPA\b|CXR\b|PET\b|MRI\b|spirometry|blood tests?|ABG\b|VBG\b|6MWT\b|echocardiogram|ECG\b|bronchoscopy|EBUS\b|pathology|sputum|sleep study|polysomnography|(?:CPAP|APAP|PAP|NIV|ASV|BPAP|VAuto)\s+(?:download|titration)|MSLT\b|MWT\b|actigraphy|oximetry|microbiology|CPET\b|FeNO\b|RHC\b|pleural fluid|mannitol|methacholine)/i.test(t);}
 var inInv=false, merged=0;
 for(i=0;i<rows.length;i++){
  var r=rows[i];if(r.h){inInv=r.h==='INVESTIGATIONS';continue;}if(r.drop||!inInv)continue;
  var clean=stripMarker(r.t);
  var inline=inlineTest(clean), title='', result='';
  if(!inline&&!invName(clean))continue;
  if(inline){title=inline[1]+':';result=inline[2];}
  else {
   var par=clean.match(/^(.+?)\s*\(([^()]+)\)\s*:?$/); var parts=par||clean.match(/^(.+?)\s+[–—-]\s+(.+)$/);
   // Require metadata-like title, not a clinical result sentence with a dash.
   if(!parts||parts[1].length>80||parts[2].length>120||/[;.!?]/.test(parts[1])||!/\b(?:\d{4}|\d{1,2}\/\d{1,2}\/\d{2,4})\b/.test(parts[2])&&r.kind!=='investigation'&&!par&&!/^(recent|today|yesterday|last week)$/i.test(parts[2]))continue;
   var j=i+1;while(j<rows.length&&rows[j].drop&&!rows[j].t)j++;
   if(j>=rows.length||rows[j].h||rows[j].drop||rows[j].kind==='investigation'||inlineTest(stripMarker(rows[j].t))||invName(rows[j].t)&&/\s[–—-]\s|\)\s*:?$|\):/.test(rows[j].t))continue;
   title=parts[1]+' ('+parts[2]+'):';result=rows[j].t;
   // All result wording is transferred before the old paragraph is deleted.
   rows[j].drop=true;rows[j].mergedInto=i;merged++;
  }
  r.kind='invbullet';r.split=0;r.label=title;r.result=result;r.out='•    '+title+' '+result;
 }
 // Match the Word reference: one blank line before opening and history, two before sign-off.
 // Prefer explicit CLINICAL HISTORY marker. It becomes a blank paragraph, not a visible heading.
 var prior='', sectionBodies=0, historyFound=false, historyActive=false, first=-1;
 var hasHistoryMarker=rows.some(function(x){return !x.drop&&x.h==='CLINICAL HISTORY';});
 for(i=0;i<rows.length;i++){
  var rr=rows[i];if(rr.drop)continue;
  if(first<0)first=i;
  if(rr.h){prior=rr.h;sectionBodies=0;historyActive=false;continue;}
  if(historyActive&&rr.kind==='body')rr.historyContinuation=true;
  if(rr.kind==='body'&&!historyFound){
   var early=['BACKGROUND MEDICAL HISTORY','MEDICATIONS','ADVERSE DRUG REACTIONS','INVESTIGATIONS'].indexOf(prior)>=0;
   var gap=i>0&&rows[i-1].drop;
   if(prior==='CLINICAL HISTORY'||(!hasHistoryMarker&&early&&(prior==='ASSESSMENT / KEY ISSUES'||(sectionBodies>0&&gap)))){
    rr.history=true;historyFound=true;historyActive=true;
    if(prior!=='CLINICAL HISTORY'&&gap&&!rows[i-1].t){rows[i-1].drop=false;rows[i-1].kind='gap';rows[i-1].out='';}
    // If no blank paragraph exists, equivalent paragraph spacing is used.
    rr.historySpace=(prior==='CLINICAL HISTORY'||(i>0&&rows[i-1].kind==='gap'))?C.historyBefore:500;
   }
  }
  sectionBodies++;
 }
 if(first>=0){rows[first].opening=true;if(first>0&&!rows[first-1].t){rows[first-1].drop=false;rows[first-1].kind='gap';rows[first-1].out='';}}
 var tail=rows.length-1, blanks=0;
 while(tail>=0&&!rows[tail].t){if(blanks<2){rows[tail].drop=false;rows[tail].kind='gap';rows[tail].out='';blanks++;}tail--;}
 // Preserve equivalent closing gap if source has fewer than two blank paragraphs.
 var closingSpace=(2-blanks)*270;
 if(reordered){for(i=0;i<rows.length;i++)rows[i].p=slots[i];}
 // Check required methods before editing. Refuse rather than silently pretend success.
 for(i=0;i<rows.length;i++){var r=rows[i],p=r.p;if(r.drop){if(r.mergedInto!==undefined&&/\n/.test(r.t))return 'ERROR: Multi-line investigation result; no changes made.';if(typeof p.Delete!=='function')return 'ERROR: Paragraph deletion not supported; no changes made.';continue;}var required=['RemoveAllElements','AddElement','SetIndLeft','SetIndFirstLine','SetSpacingBefore','SetSpacingAfter'];for(var q=0;q<required.length;q++){if(typeof p[required[q]]!=='function')return 'ERROR: Missing '+required[q]+' at body paragraph '+(i+1)+'; no changes made.';}if(raw(p,true).trim()!==txt(p)&&typeof p.SetNumbering!=='function')return 'ERROR: Native numbering detected but SetNumbering unavailable; no changes made.';if(/\n/.test(r.t))return 'ERROR: Multiple lines inside body paragraph '+(i+1)+'; no changes made. Formatter needs soft-break support.';}
 function optional(p,m,args){if(typeof p[m]==='function')p[m].apply(p,args);}
 var probe=Api.CreateRun();var methods=['AddText','SetFontFamily','SetFontSize','SetBold','SetItalic','SetUnderline','SetColor'];for(var q=0;q<methods.length;q++)if(typeof probe[methods[q]]!=='function')return 'ERROR: Missing run API '+methods[q]+'; no changes made.';
 function setColor(run,heading){
  if(typeof Api.HexColor==='function')return run.SetColor(Api.HexColor(heading?C.green:'#000000'));
  // Legacy Word API accepts three numeric RGB arguments directly.
  return run.SetColor(heading?6:0,heading?108:0,heading?107:0);
 }
 // Exercise both colours on a detached run before changing any live paragraph.
 setColor(probe,true);setColor(probe,false);
 function makeRun(t,b,it,h){var run=Api.CreateRun();run.AddText(t);run.SetFontFamily(C.font);run.SetFontSize(h?C.heading:C.body);run.SetBold(b);run.SetItalic(it);run.SetUnderline(false);setColor(run,h);return run;}
 var splitCount=0, splitSkipped=0;
 for(i=0;i<rows.length;i++){var r=rows[i];if(r.drop||!r.suffix)continue;
  if(typeof Api.CreateParagraph!=='function'||typeof r.p.InsertParagraph!=='function'){splitSkipped++;continue;}
  var sp=Api.CreateParagraph();
  try{sp.SetIndLeft(480);sp.SetIndFirstLine(-200);sp.SetSpacingBefore(0,false);sp.SetSpacingAfter(0,false);optional(sp,'SetSpacingLine',[C.line,'auto']);optional(sp,'SetJc',['left']);optional(sp,'SetContextualSpacing',[false]);optional(sp,'SetKeepNext',[false]);optional(sp,'SetKeepLines',[false]);optional(sp,'SetWidowControl',[true]);sp.AddElement(makeRun('– '+r.suffix,false,false,false));if(txt(sp)!=='– '+r.suffix){splitSkipped++;continue;}r.suffixParagraph=sp;}catch(e){splitSkipped++;}
 }
 for(i=0;i<rows.length;i++){var r=rows[i];if(r.drop)continue;r.runs=r.kind==='invbullet'?[makeRun('•    ',false,false,false),makeRun(r.label,true,true,false),makeRun(' '+r.result,false,false,false)]:r.split?[makeRun(r.out.slice(0,r.split),true,false,false),makeRun(r.out.slice(r.split),false,false,false)]:[makeRun(r.out,r.kind==='heading'||r.kind==='diagnosis'||r.kind==='medical',r.kind==='investigation',r.kind==='heading')];}
 for(i=0;i<rows.length;i++){
  var r=rows[i],p=r.p;if(r.drop)continue;
  // Remove native numbering only if present; check result before rebuilding text.
  if(raw(p,true).trim()!==txt(p)){p.SetNumbering(null);if(raw(p,true).trim()!==txt(p))return 'ERROR: This editor cannot clear native numbering. Undo formatting before continuing.';}
  p.SetIndLeft(r.kind==='medical'?1440:r.kind==='invbullet'?720:r.kind==='sub'?480:(r.kind==='diagnosis'||r.kind==='plan'?C.indent:0));p.SetIndFirstLine(r.kind==='medical'?-720:r.kind==='invbullet'?-360:r.kind==='sub'?-200:(r.kind==='diagnosis'||r.kind==='plan'?-C.indent:0));
  p.SetSpacingBefore(r.kind==='heading'?(r.h==='CLINICAL IMPRESSION'?C.impressionBefore:C.before):(r.history?r.historySpace:(r.historyContinuation?252:(r.opening?(i>0&&rows[i-1].kind==='gap'?120:390):0))),false);p.SetSpacingAfter(0,false);
  optional(p,'SetSpacingLine',[C.line,'auto']);optional(p,'SetJc',['left']);optional(p,'SetContextualSpacing',[false]);optional(p,'SetKeepNext',[r.kind==='heading'||r.kind==='investigation'||(r.kind==='diagnosis'&&i+1<rows.length&&rows[i+1].kind==='sub')]);optional(p,'SetKeepLines',[false]);optional(p,'SetWidowControl',[true]);
  if(r.suffixParagraph){
   var added=p.InsertParagraph(r.suffixParagraph,'after',true);
   if(!added||txt(added)!=='– '+r.suffix)return 'ERROR: Diagnosis subpoint insertion could not be verified. Undo formatting before continuing.';
   r.out=r.out.slice(0,r.split);r.runs=[r.runs[0]];splitCount++;optional(p,'SetKeepNext',[true]);
  }
  p.RemoveAllElements();
  for(var z=0;z<r.runs.length;z++)p.AddElement(r.runs[z]);
  if(txt(p)!==r.out)return 'ERROR: Paragraph text verification failed. Undo formatting before continuing.';
 }
 ps[end].SetSpacingBefore(closingSpace,false);ps[end].SetSpacingAfter(0,false);
 for(i=rows.length-1;i>=0;i--)if(rows[i].drop){rows[i].p.Delete();removed++;}
 return 'OK: v40 formatted '+(rows.length-removed)+' paragraphs; removed '+removed+' source/blank paragraphs (investigation pairs merged: '+merged+'; Section order adjusted: '+(reordered?'yes':'no')+'; diagnosis suffixes separated: '+splitCount+'; unsupported splits: '+splitSkipped+'). Review before saving.';
 }catch(e){return 'ERROR: '+(e.message||e)+'. Undo formatting if any changes occurred.';}
 },false,true,function(result){clearTimeout(watchdog);btn.disabled=false;status(result||'ERROR: No confirmation returned by editor. Review document before saving.');});
 } catch(e){clearTimeout(watchdog);btn.disabled=false;status('ERROR: '+(e.message||e));}
};
window.testCoastalConnection=function(){
 var el=document.getElementById('testBtn');el.disabled=true;status('Testing editor connection (read only)…');
 var timer=setTimeout(function(){el.disabled=false;status('ERROR: Editor did not answer the read-only test.');},15000);
 try{window.Asc.plugin.callCommand(function(){try{var doc=Api.GetDocument(),ps=doc.GetAllParagraphs(),a=-1,b=-1;for(var i=0;i<ps.length;i++){var t=ps[i].GetText().trim();if(a<0&&/^Dear\b/i.test(t))a=i;else if(a>=0&&/^(Yours\s+(sincerely|faithfully)|Kind regards|Best regards)\b/i.test(t)){b=i;break;}}var run=Api.CreateRun();var modern=typeof Api.HexColor==='function';if(modern){run.SetColor(Api.HexColor('#066C6B'));run.SetColor(Api.HexColor('#000000'));}else{run.SetColor(6,108,107);run.SetColor(0,0,0);}return 'Connection OK; paragraphs: '+ps.length+'; body boundaries: '+(a>=0&&b>a?'found':'NOT FOUND')+'; colour test: '+(modern?'HEX':'legacy RGB')+' accepted';}catch(e){return 'ERROR: '+(e.message||e);}},false,false,function(result){clearTimeout(timer);el.disabled=false;status(result||'ERROR: No response data returned.');});}catch(e){clearTimeout(timer);el.disabled=false;status('ERROR: '+(e.message||e));}
};
window.Asc.plugin.init=function(){status('Coastal Formatter v40 loaded — click Format current letter.');};
window.Asc.plugin.button=function(){this.executeCommand('close','');};
})(window);
