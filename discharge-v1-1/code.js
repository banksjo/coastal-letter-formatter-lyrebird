function coastalDischarge() {
    // No document writes until every text span has been matched.
    var started=false;
    try {
        var doc=Api.GetDocument(), sel=doc.GetRangeBySelect();
        
        function read(r) {
            return r.GetText({Numbering:false,NewLineSeparator:"\n",ParaSeparator:"\n",TabSymbol:"\t",NewLineParagraph:true}).replace(/\r\n?/g,"\n");
        }
        var autoRows=null,raw=sel?read(sel):"",start,end;
        if(raw.trim()){
            start=sel.GetStartPos(); end=sel.GetEndPos();
        }else{
            var ps0=doc.GetAllParagraphs(),all=[],firstHosp=-1,diagnosis=-1,finish=-1,hospCount=0;
            for(var ai=0;ai<ps0.length;ai++){
                var para=ps0[ai],parts0=read(para).replace(/\n$/,"").split("\n"),off=0;
                for(var aj=0;aj<parts0.length;aj++){
                    var line0=parts0[aj],trim0=line0.trim(),idx=all.length;
                    if(/^hospital\s*:/i.test(trim0)){firstHosp=idx;hospCount++;}
                    if(/^discharge diagnoses:?$/i.test(trim0)){
                        if(diagnosis>=0)return "order";
                        diagnosis=idx;
                    }
                    if(diagnosis>=0 && finish<0 && /^(?:yours (?:sincerely|faithfully)|kind regards|best regards|this consultation was supplemented with ambient listening|electronically signed|signed by)\b/i.test(trim0))finish=idx;
                    all.push({para:para,pos:off,line:line0});off+=line0.length+1;
                }
            }
            if(diagnosis<0||finish<=diagnosis||hospCount>1||firstHosp>diagnosis)return "select";
            if(firstHosp>=0&&diagnosis-firstHosp>18)return "select";
            autoRows=all.slice(firstHosp>=0?firstHosp:diagnosis,finish);
            var vals=[];for(var ax=0;ax<autoRows.length;ax++)vals.push(autoRows[ax].line);
            raw=vals.join("\n");start=0;end=raw.length;
        }
        if(!raw.trim() || !(end>start) || raw.length>65000) return "select";
        var lines=raw.split("\n"), plan=[], n=0, last=0, count=0, diag=false, course=false, follow=false;
        var headings=["","DISCHARGE DIAGNOSES","FOLLOW-UP PLAN","CLINICAL COURSE & INPATIENT MANAGEMENT","IMPORTANT INVESTIGATIONS","RELEVANT BACKGROUND","ALLERGIES / ADR","DISCHARGE MEDICATIONS","DISCHARGE ADVICE"];
        function span(row,offset,s,style) {
            if(s.length) plan.push({index:row,at:offset,text:s,style:style});
        }
        var offsets=[],first=true;
        for(var i=0;i<lines.length;i++){
            var line=lines[i], t=line.trim(), p=line.indexOf(t);
            offsets.push(n); n+=line.length+1;
            if(!t) continue;
            var k=t.toUpperCase().replace(/:$/,"").trim(), h=headings.indexOf(k);
            if(first && !/^hospital\s*:/i.test(t) && h!==1) return "select";
            first=false;
            if(/^(?:dear\b|regards\b|kind regards|best wishes|yours |dr\.?\s|professor\s|signed\b|electronically signed|signature\b|provider (?:no|number)|consultant respiratory|coastal respiratory|dob\b|patient\s*:|mrn\b|this consultation was supplemented|discharge summary\b|#+\s)/i.test(t)) return "boundary";
            if(h>0) {
                if(h<=last) return "order";
                last=h;count++;span(i,p,t,"heading");continue;
            }
            if(/^hospital\s*:/i.test(t) && last) return "order";
            if(last===1) diag=true;
            if(last===2) follow=true;
            if(last===3) course=true;
            var prefix="",style="label",m;
            if(last===1) prefix=t;
            else if(last===4){
                // Limit emphasis to the test label, preserving every reported value.
                m=t.match(/^(?:[•●▪–-]\s*)?[^:]{1,140}:/);
                if(m){prefix=m[0];style="test";}
            }else if(last===0) {
                m=t.match(/^(hospital|admission date|discharge date)\s*:/i);if(m)prefix=m[0];
            }else if(last===2 || last===7){
                if(/^(?:general practitioner|gp|respiratory physician|specialist|[a-z /-]+(?:physician|clinic|service|ologist|surgeon|nurse|therapist)|commenced(?:\s*\/\s*changed)?|changed|held|ceased|unchanged|changes only|new medications):?$/i.test(t))prefix=t;
                else {m=t.match(/^(?:[•–-]\s*)?(?:general practitioner|gp|respiratory physician|commenced|changed|held|ceased|unchanged):/i);if(m)prefix=m[0];}
            }
            span(i,p,prefix,style);span(i,p+prefix.length,t.slice(prefix.length),"body");
        }
        if(count<3 || !diag || !(follow||course))return "order";
        // Resolve against selected range, then try paragraph-local positions if needed.
        function valid(r,x) {
            return r && (autoRows || (r.GetStartPos()>=start && r.GetEndPos()<=end)) && read(r)===x.text;
        }
        function resolve(local) {
            var rows=[],ps,j,l,u,b,q;
            if(autoRows){rows=autoRows;}else if(local){
                ps=sel.GetAllParagraphs();
                for(j=0;j<ps.length;j++){
                    var text=read(ps[j]).replace(/\n$/,""), parts=text.split("\n");b=0;
                    for(l=0;l<parts.length;l++){rows.push({para:ps[j],pos:b,line:parts[l]});b+=parts[l].length+1;}
                }
            }
            for(j=0;j<plan.length;j++){
                var x=plan[j];u=rows[x.index];
                if(local && (!u || u.line!==lines[x.index]))return false;
                b=(local?u.pos:start+offsets[x.index])+x.at;
                q=(local?u.para:doc).GetRange(b,b+x.text.length);
                if(!valid(q,x))return false;
                x.range=q;x.container=local?u.para:doc;x.b=b;
            }
            return true;
        }
        var ok=false;
        try{if(!autoRows)ok=resolve(false);}catch(ignore){}
        if(!ok && !resolve(true))return "range";
        var modern=typeof Api.HexColor==="function";
        var green=modern?Api.HexColor("#066C6B"):null, black=modern?Api.HexColor("#000000"):null;
        for(var j=0;j<plan.length;j++){
            var r=plan[j].range;
            if(!r.SetFontFamily||!r.SetFontSize||!r.SetBold||!r.SetItalic||!r.SetColor)return "version";
        }
        started=true;
        for(j=plan.length-1;j>=0;j--){
            var item=plan[j],range=item.container.GetRange(item.b,item.b+item.text.length),head=item.style==="heading";
            if(read(range)!==item.text)return "partial";
            if(range.SetFontFamily("Arial")===false || range.SetFontSize(head?12:11)===false)return "partial";
            if(item.style!=="body" && range.SetBold(true)===false)return "partial";
            if(item.style==="test" && range.SetItalic(true)===false)return "partial";
            if(modern){if(range.SetColor(head?green:black)===false)return "partial";}
            else if(range.SetColor(head?6:0,head?108:0,head?107:0,false)===false)return "partial";
        }
        // Xestro range API uses points in the supplied export. Paragraph spacing is in twips.
        function apply(p,method,args) {
            if(typeof p[method]==="function")p[method].apply(p,args);
        }
        var layout=autoRows;
        if(!layout && sel && sel.GetAllParagraphs){
            var selected=sel.GetAllParagraphs(),temp=[];
            for(var sp=0;sp<selected.length;sp++){
                var st=read(selected[sp]).replace(/\n$/,"");
                if(st!==lines[sp]||st.indexOf("\n")>=0){temp=[];break;}
                temp.push({para:selected[sp],line:st,pos:0});
            }
            if(temp.length && temp.length===lines.length)layout=temp;
        }
        if(layout){
            var inv=[],size=0,section=0,arr=[];
            for(var a=0;a<layout.length;a++){
                var row=layout[a],text=row.line.trim(),key=text.toUpperCase().replace(/:$/,"").trim();
                var hh=headings.indexOf(key);
                if(hh>0)section=hh;
                if(row.pos!==0||read(row.para).replace(/\n$/,"")!==row.line)continue;
                var info={p:row.para,t:text,heading:hh>0,bullet:/^[•▪●]\s/.test(text),keep:hh>0||/^(hospital:|admission date:.*|general practitioner|respiratory physician|unchanged|commenced|changed|held|ceased|commenced \/ changed)$/i.test(text)};
                if(section===4&&hh<1&&text){inv.push(info);size+=text.length;}
                arr.push(info);
            }
            if(inv.length<=4 && size<650)for(var hidx=0;hidx<inv.length-1;hidx++)inv[hidx].keep=true;
            for(var z=0;z<arr.length;z++){
                var v=arr[z],para2=v.p;
                if(!v.t && (z===0||z===arr.length-1))continue;
                apply(para2,"SetSpacingBefore",[v.heading?60:0,false]);
                apply(para2,"SetSpacingAfter",[v.bullet?40:0,false]);
                apply(para2,"SetSpacingLine",v.t?[240,"auto"]:[60,"exact"]);
                apply(para2,"SetContextualSpacing",[false]);
                apply(para2,"SetJc",["left"]);
                apply(para2,"SetKeepNext",[v.keep||!v.t]);
                apply(para2,"SetKeepLines",[v.t.length<650]);
                if(v.bullet){apply(para2,"SetIndLeft",[240]);apply(para2,"SetIndFirstLine",[-240]);}
            }
        }
        return "done";
    }catch(err){return started?"partial":"version";}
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
var msg={connected:"Connection OK. No document changes.",done:"Formatted. Review the headings, results and signature before saving.",select:"Select the summary from Hospital through the last clinical line, excluding the footer and signature. Then retry.",boundary:"Possible non-clinical text included. Select the clinical body only.",order:"Check for one set of discharge headings in the correct order.",range:"Could not verify text boundaries. No changes. Select the clinical body and retry.",version:"Required editor features unavailable. Check the ONLYOFFICE version.",partial:"Stopped during formatting. Check the draft and undo before retrying."};
function run(test){
 lock(true);state(test?"Testing connection…":"Checking summary…");
 var expired=false;
 var timer=setTimeout(function(){expired=true;state("No response. Review the document before reopening the panel.");},15000);
 function finish(code){clearTimeout(timer);if(expired)return;lock(false);state(msg[code]||"No status returned. Check the draft.");}
 try{window.Asc.plugin.callCommand(test?testEditor:coastalDischarge,false,!test,finish);}catch(e){finish("version");}
}
if(window.Asc && window.Asc.plugin){
window.Asc.plugin.init=function(){el("formatBtn").onclick=function(){run(false);};el("testBtn").onclick=function(){run(true);};lock(false);state("Coastal Discharge v1.2 ready.");};
window.Asc.plugin.button=function(){this.executeCommand("close","");};
}else{window.addEventListener("load",function(){state("Editor bridge unavailable. Check plugin installation.");});}
})();
