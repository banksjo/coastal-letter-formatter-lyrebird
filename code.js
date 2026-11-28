(function(window) {
  'use strict';
  function status(s, error) {
    var el = document.getElementById('status');
    if (el) { el.textContent = s; el.style.color = error ? '#a32222' : '#066C6B'; }
  }
  window.formatCoastalLetter = function() {
    var btn = document.getElementById('formatBtn');
    if (btn) btn.disabled = true;
    status('Formatting clinical body...', false);
    window.Asc.plugin.callCommand(function() {
      try {
        // Editable configuration: point sizes are in half-points; spacing/indents in twips.
        var C = { font:'Calibri', body:23, heading:24, rgb:[6,108,107], before:120, indent:360 };
        var headings = ('ASSESSMENT / KEY ISSUES|ASSESSMENT|ASSESSMENT AND ISSUES|BACKGROUND MEDICAL HISTORY|PAST MEDICAL HISTORY|MEDICAL HISTORY|MEDICATIONS|CURRENT MEDICATIONS|ADVERSE DRUG REACTIONS|ADR|ALLERGIES|INVESTIGATIONS|EXAMINATION|EXAMINATION FINDINGS|SMOKING STATUS|SMOKING HISTORY|OCCUPATION / EXPOSURES|OCCUPATIONAL HISTORY|EXPOSURE HISTORY|FAMILY HISTORY|SOCIAL HISTORY|CLINICAL IMPRESSION|IMPRESSION|PLAN|MANAGEMENT PLAN|FOLLOW-UP|FOLLOW UP').split('|');
        var doc=Api.GetDocument(), ps=doc.GetAllParagraphs();
        function txt(p, numbering) { return (p.GetText({Numbering:!!numbering,Math:true,NewLineSeparator:'\n',TabSymbol:'\t'})||'').replace(/\u00a0/g,' ').trim(); }
        function norm(s) { return s.replace(/^\*\*|\*\*$/g,'').replace(/:$/,'').trim().replace(/\s*\/\s*/g,' / ').replace(/\s+/g,' ').toUpperCase(); }
        function heading(s) { return headings.indexOf(norm(s))>=0; }
        function close(s) { return /^(?:Yours sincerely|Yours faithfully|Kind regards|Regards|Best regards)[,;.]?$/i.test(s); }
        var start=-1,end=-1,i;
        for(i=0;i<ps.length;i++) { if(/^Dear\s+\S/i.test(txt(ps[i]))) { start=i; break; } }
        for(i=start+1;start>=0 && i<ps.length;i++) { if(close(txt(ps[i]))) { end=i; break; } }
        if(start<0||end<0||end<=start+1) return 'STOP: Could not find both Dear ... and a closing salutation. Nothing changed.';
        var found=false;
        for(i=start+1;i<end;i++) if(heading(txt(ps[i]))) found=true;
        if(!found) return 'STOP: No recognised clinical headings. Nothing changed.';
        // Fail before edits if essential API methods are unavailable.
        var probe=ps[start+1], methods=['SetFontFamily','SetFontSize','SetColor','SetBold','SetItalic','SetSpacingBefore','SetSpacingAfter','SetIndLeft','SetContextualSpacing','SetKeepNext','Delete'];
        for(i=0;i<methods.length;i++) if(typeof probe[methods[i]]!=='function') return 'STOP: Missing editor API '+methods[i]+'. Nothing changed.';
        var color=typeof Api.CreateRGBColor==='function'?Api.CreateRGBColor(C.rgb[0],C.rgb[1],C.rgb[2]):Api.HexColor('#066C6B');
        var black=typeof Api.CreateRGBColor==='function'?Api.CreateRGBColor(0,0,0):Api.HexColor('#000000');
        function base(p) { p.SetFontFamily(C.font);p.SetFontSize(C.body);p.SetColor(black);p.SetSpacingBefore(0,false);p.SetSpacingAfter(0,false);p.SetContextualSpacing(false); }
        function title(s) {
          // A title must be standalone and contain no semicolon or result-like text.
          if(/[;\n]/.test(s)) return false;
          if(/^\*[^*]+\*$/.test(s)) return true;
          var test=/^(?:(?:Complex|Diagnostic|Ambulatory|In-lab|Home|Overnight|Postural)\s+)*(?:RFTs?|PFTs?|Spirometry|Lung function(?: tests?)?|Respiratory function tests?|FeNO|6MWT|6-minute walk test|ABG|VBG|CT(?: chest| sinuses)?|HRCT|CTPA|CXR|PET\/CT|PET|MRI|Echocardiogram|Echocardiography|ECG|RHC|Blood tests?|Blood gases|Sputum culture|Microbiology|Bronchoscopy|Histology|Pathology|EBUS(?:-TBNA)?|PSG(?: with TcCO₂)?|Polysomnography|Sleep study|(?:CPAP|APAP|PAP|BPAP|NIV|ASV) (?:download|titration)(?: study)?|Oximetry|MSLT|MWT|Actigraphy|Sleep diary)$/i;
          var stem=s.replace(/\s+[–—-]\s+.+$/,'').replace(/:$/,'').trim();
          return test.test(stem);
        }
        var mode='', remove=[], count=0, warn=0;
        for(i=start+1;i<end;i++) {
          var p=ps[i], s=txt(p), h=norm(s);
          if(!s) continue;
          if(heading(s)) {
            var j=i+1;while(j<end&&!txt(ps[j]))j++;
            if(j===end||heading(txt(ps[j]))) { for(var k=i;k<j;k++)remove.push(k);mode='';continue; }
            mode=h;base(p);p.SetFontSize(C.heading);p.SetColor(color);p.SetBold(true);p.SetItalic(false);p.SetIndLeft(0);p.SetSpacingBefore(C.before,false);p.SetKeepNext(true);count++;continue;
          }
          base(p);
          var numbered=/^\s*\d+[.)]\s+/.test(s)||/^\s*\d+[.)]\s+/.test(txt(p,true));
          var dash=/^\s*[-–—•]\s+/.test(s);
          var assess=/^ASSESSMENT/.test(mode), plan=/^(?:PLAN|MANAGEMENT PLAN)$/.test(mode);
          if((assess||plan)&&numbered) { p.SetBold(assess);p.SetItalic(false);p.SetIndLeft(0); }
          else if(dash && /ASSESSMENT|PLAN|HISTORY/.test(mode)) { p.SetBold(false);p.SetItalic(false);p.SetIndLeft(C.indent); }
          else if(mode==='INVESTIGATIONS'&&title(s)) { p.SetBold(false);p.SetItalic(true);p.SetKeepNext(true);p.SetIndLeft(0); }
          else { p.SetIndLeft(0); /* Preserve existing inline emphasis in ordinary prose. */ if((assess||plan)&&!numbered)warn++; }
        }
        // Only remove truly empty recognised sections. Never delete non-empty prose or explicit negatives.
        for(i=remove.length-1;i>=0;i--) ps[remove[i]].Delete();
        return 'OK: '+count+' headings formatted; '+remove.length+' empty-section paragraphs removed. '+(warn?'Check unnumbered assessment/plan paragraphs. ':'')+'Review before saving.';
      } catch(e) { return 'ERROR: '+(e.message||String(e))+'. Review document and undo if needed.'; }
    },true,true,function(result){if(btn)btn.disabled=false;var s=String(result||'No result returned; check document.');status(s,!/^OK:/.test(s));});
  };
  window.Asc.plugin.init=function(){status('Coastal Formatter v26 loaded.',false);};
  window.Asc.plugin.button=function(){this.executeCommand('close','');};
})(window);
