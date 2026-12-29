function coastalDischarge(){
    // Xestro template V3. Recognition is by paragraph text, never patient details or fixed row numbers.
    var started=false,phase="reading",rowNo=0;
    try {
        var doc=Api.GetDocument(),ps=doc.GetAllParagraphs(),rows=[],titles=[],end=-1,stop=-1;
        function text(p){return p.GetText({Numbering:false,NewLineSeparator:"\n",ParaSeparator:"\n",TabSymbol:"\t",Math:true}).replace(/\r\n?/g,"\n");}
        function key(s){return s.replace(/[\u200B\uFEFF]/g,"").trim().replace(/[:\s]+$/,"").replace(/[–—‑-]/g," ").replace(/\s+/g," ").toUpperCase();}
        function heading(k){
            if(/^(?:DISCHARGE |FINAL )?DIAGNOS(?:IS|ES)$/.test(k))return 1;
            if(/^(?:OUTPATIENT )?FOLLOW UP(?: PLAN| ARRANGEMENTS)?$/.test(k))return 2;
            if(/^(?:CLINICAL COURSE(?: (?:AND|&) INPATIENT MANAGEMENT)?|INPATIENT MANAGEMENT|HOSPITAL COURSE)$/.test(k))return 3;
            if(/^(?:(?:IMPORTANT|KEY|RELEVANT) )?INVESTIGATIONS(?: AND RESULTS)?$/.test(k))return 4;
            if(/^(?:RELEVANT BACKGROUND|BACKGROUND(?: MEDICAL HISTORY)?|PAST MEDICAL HISTORY)$/.test(k))return 5;
            if(/^(?:ALLERGIES|ADRS?|ALLERGIES *[\x2f&] *ADRS?|ADRS? *[\x2f&] *ALLERGIES|ADVERSE DRUG REACTIONS)$/.test(k))return 6;
            if(/^(?:(?:DISCHARGE|CURRENT) )?MEDICATIONS?(?: (?:AT|ON) DISCHARGE)?$/.test(k))return 7;
            if(/^(?:DISCHARGE (?:ADVICE|INSTRUCTIONS)|PATIENT ADVICE)$/.test(k))return 8;
            return 0;
        }
        for(var i=0;i<ps.length;i++){
            var raw=text(ps[i]).replace(/\n$/,""),lines=raw.split("\n"),pos=0;
            for(var j=0;j<lines.length;j++){
                var s=lines[j],t=s.trim(),k=key(t);
                if(/^DISCHARGE SUMMARY(?: (?:OF |FOR )?HOSPITAL ADMISSION)?$/.test(k))titles.push(rows.length);
                rows.push({p:ps[i],pi:i,s:s,t:t,k:k,base:pos,off:pos+(t?s.indexOf(t):0),single:lines.length===1,h:heading(k)});
                pos+=s.length+1;
            }
        }
        if(titles.length!==1)return "title";
        var start=titles[0];
        for(i=start+1;i<rows.length;i++){
            t=rows[i].t;
            if(/^yours\s+(?:sincerely|faithfully)\b/i.test(t)){end=i;break;}
            if(stop<0 && /^this consultation was supplemented with ambient listening/i.test(t))stop=i;
        }
        if(end<0||!rows[start].single||!rows[end].single)return "boundary";
        if(stop<0)stop=end;
        while(stop>start+1&&!rows[stop-1].t)stop--;
        if(stop<=start+1||stop-start>1200)return "boundary";
        var plan=[],layout=[],first=-1,sec=0,seen={},sections=0,drop=null,inv=[],invSize=0;
        function add(r,at,s,kind){if(s)plan.push({p:r.p,b:r.off+at,s:s,kind:kind,line:i-start+1,sec:sec,whole:r.single&&s===r.t});}
        function next(n){while(n<stop&&!rows[n].t)n++;return n;}
        first=next(start+1);
        if(first>=stop)return "order";
        var hr=rows[first],m=hr.t.match(/^hospital\s*:\s*/i),hospital=-1;
        if(m||hr.k==="HOSPITAL"){
            var len=m?m[0].length:hr.t.length;
            hospital=len<hr.t.length?first:next(first+1);
            if(hospital>=stop||rows[hospital].h||/^(admission|discharge) date\b/i.test(rows[hospital].t))return "hospital";
            
            drop={p:hr.p,b:hr.off,s:hr.t.slice(0,len),only:hospital!==first,plain:hr.single};
        }else if(!hr.h && !/^(?:admission|discharge) date\b/i.test(hr.t) &&
            (/\b(?:hospital|clinic|medical cent(?:re|er)|health service|infirmary)\b/i.test(hr.t)|| (next(first+1)<stop&&/^admission date\b/i.test(rows[next(first+1)].t))))hospital=first;
        for(i=start;i<stop;i++){
            var r=rows[i],h=r.h;
            t=r.t;k=r.k;
            if(i>start&&/^(?:dear\s|kind regards|best regards|yours\s|electronically signed|patient name:|DOB:|Re:|provider no:)/i.test(t))return "boundary";
            if(i>first&&/^hospital\s*:/i.test(t))return "order";
            if(h){sec=h;if(!seen[h])sections++;seen[h]=true;}
            var kind="body",prefix="",skip=0;
            if(i===start)kind="title";
            else if(drop&&drop.only&&i===first)kind="empty";
            else if(i===hospital){kind="hospital";if(drop&&i===first)skip=drop.s.length;}
            else if(!t)kind="empty";
            else if(h)kind="heading";
            else if(sec===1)kind="diagnosis";
            else if(sec===4){
                m=t.match(/^(?:[•▪●–-]\s*)?(?:[^:\n]{1,135}:|[^:\n]{1,115}\)\s+[–—-])/);
                if(m){prefix=m[0];kind="test";}
            }else if(!sec){
                m=t.match(/^(?:admission date|discharge date|date of admission|date of discharge)\s*:/i);
                if(m){kind="date";prefix=m[0];}
            }else if(sec===2||sec===7){
                if(/^(?:GENERAL PRACTITIONER|GP|RESPIRATORY PHYSICIAN|SPECIALIST|[A-Z &/]+(?:PHYSICIAN|CLINIC|SERVICE|OLOGIST|SURGEON|NURSE|THERAPIST)|COMMENCED(?:\s*\/\s*CHANGED)?|CHANGED|HELD|CEASED|UNCHANGED|NEW MEDICATIONS|CHANGES ONLY|CONTINUED|STOPPED|NEW|WITHHELD)$/.test(k))kind="label";
                else {m=t.match(/^(?:[•–-]\s*)?(?:general practitioner|gp|respiratory physician|commenced|changed|held|ceased|unchanged|continued|stopped):/i);if(m){kind="inline";prefix=m[0];}}
            }
            if(kind!=="empty"){
                add(r,skip,prefix||t.slice(skip),kind);
                if(prefix)add(r,prefix.length,t.slice(prefix.length),"body");
            }
            var v={row:r,kind:kind,sec:sec,bullet:/^[•▪●–-]\s/.test(t),keep:/^(title|hospital|heading|label|empty)$/.test(kind)||/^admission date/i.test(t)};
            layout.push(v);
            if(sec===4&&kind!=="heading"&&kind!=="empty"){inv.push(v);invSize+=t.length;}
        }
        if(sections<2||!(seen[1]||seen[2]||seen[3]))return "order";
        if(inv.length<=4&&invSize<650)for(i=0;i<inv.length-1;i++)inv[i].keep=true;
        // Range reads can include a paragraph marker, omit edge spaces or fold nonbreaking spaces.
        // Normalisation is for style comparisons only. Never use it to verify a deletion.
        function norm(s){return s.replace(/[\u200b\ufeff]/g,"").replace(/\s+/g," ").trim();}
        var notes=[],skipped=0,styled=0,sectionsNamed=["admission","diagnoses","follow-up","course","investigations","background","allergies","medications","advice"];
        function note(x){
            var label=(x.kind==="title"?"title":sectionsNamed[x.sec||0])+" (line "+x.line+")";
            if(notes.indexOf(label)<0)notes.push(label);
            skipped++;
        }
        function readRange(p,a,b){
            try{return a===null?p.GetRange():p.GetRange(a,b);}catch(e){return null;}
        }
        function matches(q,s){try{return q&&norm(s)!==""&&norm(text(q))===norm(s);}catch(e){return false;}}
        function get(x){
            var q;
            if(x.whole){
                q=readRange(x.p,null,null);
                if(matches(q,x.s))return q;
            }
            q=readRange(x.p,x.b,x.b+x.s.length);
            if(matches(q,x.s))return q;
            // Search only in this paragraph. Accept a unique, exact match for the intended wording.
            if(!x.whole && x.s.trim().length>2){
                var original=text(x.p),w=x.s.trim(),at=original.indexOf(w);
                if(at>=0&&at===original.lastIndexOf(w)){
                    q=readRange(x.p,at,at+w.length);
                    if(matches(q,w))return q;
                }
            }
            return null;
        }
        var modern=typeof Api.HexColor==="function",green=modern?Api.HexColor("#066C6B"):null,black=modern?Api.HexColor("#000000"):null;
        function set(p,fn,args){if(typeof p[fn]==="function")p[fn].apply(p,args);}
        function font(q,c){
            var g=c==="title"||c==="hospital"||c==="heading";
            if(q.SetFontFamily("Arial")===false||q.SetFontSize(c==="title"?14:c==="hospital"?12:11)===false)return false;
            if(c!=="body"&&q.SetBold(true)===false)return false;
            if(c==="test"&&q.SetItalic(true)===false)return false;
            if(modern)return q.SetColor(g?green:black)!==false;
            return q.SetColor(g?6:0,g?108:0,g?107:0,false)!==false;
        }
        // Style before any optional label removal. A mismatch stays local to that text span.
        phase="text";
        for(i=plan.length-1;i>=0;i--){
            var x=plan[i],q=get(x);rowNo=x.line;
            if(!q){note(x);continue;}
            started=true;
            if(!font(q,x.kind))return "partial";
            styled++;
        }
        if(!styled)return "unmatched";
        var remove=null;
        if(drop && drop.plain){
            try{
                var exact=readRange(drop.p,drop.b,drop.b+drop.s.length);
                if(exact&&text(exact)===drop.s&&typeof exact.Delete==="function"&&/^hospital\s*:?\s*$/i.test(drop.s)){
                    remove=exact;
                }
            }catch(ignore){}
        }
        phase="spacing";
        var blanks=0;
        for(i=0;i<layout.length;i++){
            var a=layout[i],p=a.row.p,empty=a.kind==="empty";
            rowNo=i+1;
            if(!a.row.single)continue;
            if(drop&&drop.only&&a.row===hr&&!remove)continue;
            var before=a.kind==="heading"?Math.max(0,240-20*blanks):a.kind==="label"&&blanks?Math.max(0,140-20*blanks):0;
            if(empty)blanks++;else blanks=0;
            set(p,"SetSpacingBefore",[before,false]);set(p,"SetSpacingAfter",[a.kind==="title"?120:a.bullet?40:0,false]);
            set(p,"SetSpacingLine",empty?[20,"exact"]:[240,"auto"]);
            set(p,"SetJc",[a.kind==="title"?"center":"left"]);
            set(p,"SetContextualSpacing",[false]);set(p,"SetKeepNext",[a.keep]);
            set(p,"SetKeepLines",[a.row.t.length<650]);
            if(a.bullet){set(p,"SetIndLeft",[a.sec===3?710:240]);set(p,"SetIndFirstLine",[-240]);}
            if(i>0&&layout[i-1].kind==="empty"&&a.kind==="body"&&!a.sec)set(p,"SetSpacingBefore",[180,false]);
        }
        if(drop){
            phase="label";rowNo=first-start+1;
            var beforeText=text(drop.p),expect=beforeText.slice(0,drop.b)+beforeText.slice(drop.b+drop.s.length);
            if(remove&&text(remove)===drop.s&&beforeText.slice(drop.b,drop.b+drop.s.length)===drop.s){
                if(remove.Delete()===false||text(drop.p)!==expect)return "partial";
            }else note({line:rowNo,kind:"hospital",sec:0});
        }
        if(skipped)return "review|"+notes.slice(0,3).join(", ")+(notes.length>3?" and "+(notes.length-3)+" more":"");
        return "done";
    }catch(err){return started?"error|"+phase+" at line "+rowNo:"version";}
}

(function(){
function el(id){return document.getElementById(id);}
function state(t){el("status").textContent=t;}
function lock(x){el("formatBtn").disabled=x;el("testBtn").disabled=x;}
function testEditor(){
 try{
 var d=Api.GetDocument(),p=d.GetAllParagraphs();
 return d.GetRangeBySelect && p.length && p[0].GetRange && p[0].GetText ? "connected":"version";
 }catch(e){return "version";}
}
var msg={connected:"Connection OK. No document changes.",done:"Formatted. Review the headings, results and signature before saving.",title:"No changes. Check for exactly one standalone Discharge Summary of Hospital Admission title.",hospital:"Check the hospital name and label. Use separate paragraphs or remove just the Hospital label and retry.",boundary:"No changes. Check the title and Yours sincerely paragraphs and the text between them.",order:"No changes. Check the hospital line and section headings.",unmatched:"No changes. No text spans matched in this editor.",version:"Required editor features unavailable. Check the ONLYOFFICE version.",partial:"Formatting stopped. Undo this run and check the draft before trying again."};
function run(test){
 lock(true);state(test?"Testing connection…":"Checking summary…");
 var expired=false;
 var timer=setTimeout(function(){expired=true;state("No response. Review the document before reopening the panel.");},15000);
 function finish(code){clearTimeout(timer);if(expired)return;lock(false);if(typeof code==="string"&&code.indexOf("review|")===0){state("Formatted matched text. Check skipped formatting in "+code.slice(7)+". Lines count from the title.");return;}if(typeof code==="string"&&code.indexOf("error|")===0){state("Stopped during "+code.slice(6)+". Undo this run before retrying.");return;}state(msg[code]||"No status returned. Check the draft.");}
 try{window.Asc.plugin.callCommand(test?testEditor:coastalDischarge,false,!test,finish);}catch(e){finish("version");}
}
if(window.Asc && window.Asc.plugin){
window.Asc.plugin.init=function(){el("formatBtn").onclick=function(){run(false);};el("testBtn").onclick=function(){run(true);};lock(false);state("Coastal Discharge v1.4 ready.");};
window.Asc.plugin.button=function(){this.executeCommand("close","");};
}else{window.addEventListener("load",function(){state("Editor bridge unavailable. Check plugin installation.");});}
})();
