/* Gantt renderer for the Timetable add-in.
 *
 * Like calendar.js this is pure view code: items in, DOM out. It knows nothing
 * about Excel or transport, so the big-view dialog drives it exactly like the
 * calendar. Layout, left to right:
 *
 *   [ Task or milestone | Est. start | Est. end | Status ] [ day-by-day timeline ]
 *
 * - Month band + day numbers on top, weekends shaded, a "today" line.
 * - Non-async tasks skip weekends (same rule as the calendar), so a task that
 *   runs Fri->Tue is drawn as two segments with a gap, like the reference.
 *   "async" tasks are drawn as one continuous bar.
 * - Status uses the same three looks as the calendar: Pending = hollow outline,
 *   Ongoing = solid, Done = grey. Real borders, not inset shadows, so the PNG
 *   export (html2canvas) keeps them.
 * - Drag a bar to move it, drag an end to resize it; Gantt.enableDrag reports
 *   the new dates through opts.onEdit(id, startISO, endISO).
 */
(function (global) {
  "use strict";

  var MON = ["January","February","March","April","May","June","July","August",
             "September","October","November","December"];
  var STATUSES = ["Pending","Ongoing","Done"];
  var STATUS_LABEL = { Pending:"Not started", Ongoing:"In progress", Done:"Complete" };
  var SG = { Pending:"○", Ongoing:"▶", Done:"✓" };
  var DONE_FILL = "#e4e9ee", DONE_INK = "#5a656f", DONE_EDGE = "#9aa6b2";

  var DENSITY = {
    compact:     { dayW:18, rowH:24, barH:15, fs:11.5, hfs:11, leftName:230 },
    comfortable: { dayW:24, rowH:30, barH:20, fs:12.5, hfs:12, leftName:280 },
    large:       { dayW:30, rowH:36, barH:25, fs:13.5, hfs:13, leftName:340 },
    xlarge:      { dayW:38, rowH:44, barH:32, fs:15.5, hfs:15, leftName:420 }
  };

  /* ---- dates (local, date-only) ---- */
  function parseD(s){ if(!s) return null; var p=String(s).split("-").map(Number);
    if(!p[0]) return null; return new Date(p[0],p[1]-1,p[2]); }
  function fmtISO(d){ return d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+
    "-"+String(d.getDate()).padStart(2,"0"); }
  function addDays(d,n){ var x=new Date(d); x.setDate(x.getDate()+n); return x; }
  function daysBetween(a,b){ return Math.round((b-a)/86400000); }
  function today0(){ var t=new Date(); return new Date(t.getFullYear(),t.getMonth(),t.getDate()); }
  function isWeekend(d){ var g=d.getDay(); return g===0||g===6; }
  function nice(d){ return MON[d.getMonth()].slice(0,3)+" "+d.getDate(); }
  function esc(s){ return String(s==null?"":s).replace(/[&<>"]/g,function(c){
    return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]; }); }

  function iStart(it){ return parseD(it.start); }
  function iEnd(it){ var e=it.end?parseD(it.end):null, s=iStart(it); return (e&&e>s)?e:s; }

  /* ---- colour (same contrast rules as the calendar) ---- */
  function rgb(hex){ var h=String(hex||"#2e86c1").replace("#","");
    return [parseInt(h.slice(0,2),16)||0,parseInt(h.slice(2,4),16)||0,parseInt(h.slice(4,6),16)||0]; }
  function lin(v){ v/=255; return v<=0.03928?v/12.92:Math.pow((v+0.055)/1.055,2.4); }
  function deepen(hex){            // darken until white text clears 4.5:1
    var c=rgb(hex), g=0;
    function ratio(){ return 1.05/(0.2126*lin(c[0])+0.7152*lin(c[1])+0.0722*lin(c[2])+0.05); }
    while(ratio()<4.5 && g++<40) c=c.map(function(v){ return Math.round(v*0.93); });
    return "rgb("+c.join(",")+")";
  }

  /* Split an item into the day-runs actually drawn. Async items (and
     single-day ones) are one run; otherwise weekends cut the bar. */
  function segments(it){
    var s=iStart(it), e=iEnd(it);
    if(it.async || +s===+e) return [{ from:s, to:e }];
    var segs=[], cur=null;
    for(var d=new Date(s); d<=e; d=addDays(d,1)){
      if(isWeekend(d)){ if(cur){ segs.push(cur); cur=null; } continue; }
      if(!cur) cur={ from:new Date(d), to:new Date(d) }; else cur.to=new Date(d);
    }
    if(cur) segs.push(cur);
    return segs.length ? segs : [{ from:s, to:e }];
  }

  function visibleItems(items, hidden){
    return items.filter(function(it){
      return iStart(it) && (hidden||[]).indexOf(it.status)===-1; });
  }

  function summary(items){
    var c={ total:items.length, Pending:0, Ongoing:0, Done:0 };
    items.forEach(function(it){ if(c[it.status]!=null) c[it.status]++; });
    c.open=c.total-c.Done;
    return c;
  }

  function mkeyDate(k){ var p=String(k||"").split("-"); return p.length===2&&p[0]!==""
    ? new Date(+p[0],+p[1],1) : null; }
  function isoWeek(d){
    var x=new Date(d.getFullYear(),d.getMonth(),d.getDate());
    x.setDate(x.getDate()+3-((x.getDay()+6)%7));
    var first=new Date(x.getFullYear(),0,4);
    return 1+Math.round(((x-first)/86400000-3+((first.getDay()+6)%7))/7);
  }

  function range(vis, today, mfrom, mto){
    var min=null, max=null, from, to;
    vis.forEach(function(it){ var s=iStart(it), e=iEnd(it);
      if(!min||s<min) min=s; if(!max||e>max) max=e; });
    if(!min){ min=today; max=addDays(today,13); }
    // a little air either side, and never narrower than two weeks
    from=addDays(min,-1); to=addDays(max,2);
    if(daysBetween(from,to)<13) to=addDays(from,13);
    // explicit month scope (the Months pickers) overrides the padding
    var mf=mkeyDate(mfrom), mt=mkeyDate(mto);
    if(mf) from=mf;
    if(mt){ var le=new Date(mt.getFullYear(),mt.getMonth()+1,0); if(!mf||le>=from) to=le; }
    if(to<from) to=addDays(from,13);
    return { from:from, to:to, days:daysBetween(from,to)+1 };
  }

  function barStyle(el, it){
    var col=it.color||"#2e86c1";
    if(it.status==="Done"){
      el.style.backgroundColor=DONE_FILL; el.style.color=DONE_INK;
      el.style.border="1px solid "+DONE_EDGE;
    } else if(it.status==="Ongoing"){
      el.style.backgroundColor=deepen(col); el.style.color="#fff";
      el.style.border="1px solid rgba(0,0,0,.25)";
    } else {
      el.style.backgroundColor="#fff"; el.style.color=deepen(col);
      el.style.border="2px solid "+col;
    }
  }

  function render(target, items, opts){
    opts=opts||{};
    var D={}, base=DENSITY[opts.density]||DENSITY.comfortable;
    for(var dk in base) D[dk]=base[dk];
    var today=opts.today||today0();
    // row window: "start from row N" / "to row M" over the sheet order
    var listed=visibleItems(items, opts.hidden);
    var r0=opts.rowFrom!=null&&opts.rowFrom!==""?Math.max(0,+opts.rowFrom):0;
    var r1=opts.rowTo!=null&&opts.rowTo!==""?Math.min(listed.length-1,+opts.rowTo):listed.length-1;
    listed=listed.slice(r0, r1>=r0?r1+1:r0);
    var rg=range(listed, today, opts.from, opts.to);
    var vis=listed.filter(function(it){ return iEnd(it)>=rg.from && iStart(it)<=rg.to; });
    var all=listed;
    var sw=Math.round(D.fs*6.2);
    var leftW=D.leftName+3*sw;                              // name + start/end/status
    if(opts.fitMonths && opts.viewWidth){                  // "months per row" = months across the window
      var avail=opts.viewWidth-leftW-24;
      D.dayW=Math.max(6, Math.min(60, Math.floor(avail/(+opts.fitMonths*30.44))));
    }
    var W=rg.days*D.dayW;
    var showNums=D.dayW>=14;

    var prev=target.querySelector(".gt-scroll"), keepL=prev?prev.scrollLeft:0, keepT=prev?prev.scrollTop:0;
    target.innerHTML="";
    var wrap=document.createElement("div"); wrap.className="gt";
    wrap.style.setProperty("--gt-fs",D.fs+"px");
    wrap.style.setProperty("--gt-hfs",D.hfs+"px");
    wrap.style.setProperty("--gt-row",D.rowH+"px");
    wrap.style.setProperty("--gt-day",D.dayW+"px");
    wrap.style.setProperty("--gt-sw",sw+"px");
    wrap.style.setProperty("--gt-lw",leftW+"px");
    wrap.style.setProperty("--gt-hh",Math.round(D.rowH*(1.35+(opts.weekNums?0.55:0)))+"px");
    wrap.dataset.from=fmtISO(rg.from); wrap.dataset.dayw=D.dayW;

    /* ---- title + roll-up, as in the reference ---- */
    var sm=summary(all);
    var head=document.createElement("div"); head.className="gt-title";
    head.innerHTML='<div class="gt-h1">'+esc(opts.title||"Timetable")+"</div>"+
      '<div class="gt-sum">'+
        "<span>Tasks: <b>"+sm.total+"</b></span>"+
        "<span>Complete: <b>"+sm.Done+"</b></span>"+
        "<span>In progress: <b>"+sm.Ongoing+"</b></span>"+
        "<span>Not started: <b>"+sm.Pending+"</b></span>"+
        "<span>Open: <b>"+sm.open+"</b></span></div>";
    var si=document.createElement("div"); si.className="gt-selinfo"; si.style.display="none";
    head.appendChild(si);
    wrap.appendChild(head);

    var scroll=document.createElement("div"); scroll.className="gt-scroll";
    var inner=document.createElement("div"); inner.className="gt-inner";
    inner.style.width=(leftW+W)+"px";

    /* ---- header ---- */
    var hrow=document.createElement("div"); hrow.className="gt-hrow";
    var hl=document.createElement("div"); hl.className="gt-l gt-hl";
    hl.style.width=leftW+"px";
    hl.innerHTML='<span class="gt-c gt-name">Task or milestone</span>'+
      '<span class="gt-c gt-d">Est. start</span><span class="gt-c gt-d">Est. end</span>'+
      '<span class="gt-c gt-st">Status</span>';
    hrow.appendChild(hl);
    var hr=document.createElement("div"); hr.className="gt-hr"; hr.style.width=W+"px";
    var mon=document.createElement("div"); mon.className="gt-months";
    var wks=null;
    if(opts.weekNums){
      wks=document.createElement("div"); wks.className="gt-weeks";
      var wd=new Date(rg.from);
      while(wd<=rg.to){
        var toMon=(7-((wd.getDay()+6)%7))%7||7, wEnd=addDays(wd,toMon-1);
        if(wEnd>rg.to) wEnd=rg.to;
        var wn=daysBetween(wd,wEnd)+1, wc=document.createElement("div");
        wc.className="gt-wk"; wc.style.width=(wn*D.dayW)+"px";
        wc.textContent = wn*D.dayW>=30 ? "W"+isoWeek(wd) : (wn*D.dayW>=14 ? isoWeek(wd) : "");
        wks.appendChild(wc); wd=addDays(wEnd,1);
      }
    }
    var dys=document.createElement("div"); dys.className="gt-days";
    var mi=0, d=new Date(rg.from), firstY=rg.from.getFullYear();
    while(d<=rg.to){
      var mEnd=new Date(d.getFullYear(), d.getMonth()+1, 0);
      if(mEnd>rg.to) mEnd=rg.to;
      var n=daysBetween(d,mEnd)+1;
      var cell=document.createElement("div");
      cell.className="gt-mon m"+(mi++%2); cell.style.width=(n*D.dayW)+"px";
      // short spans can't fit the full name; keep it readable
      var label=MON[d.getMonth()]+(d.getFullYear()!==firstY?" "+d.getFullYear():"");
      // the label is sticky: it stays pinned beside the task table while its month is in view
      var ml=document.createElement("span"); ml.className="gt-ml";
      ml.textContent = n*D.dayW<70 ? MON[d.getMonth()].slice(0,3) : label;
      cell.appendChild(ml);
      mon.appendChild(cell);
      d=addDays(mEnd,1);
    }
    for(var i=0;i<rg.days;i++){
      var dd=addDays(rg.from,i), dc=document.createElement("div");
      dc.className="gt-dn"+(isWeekend(dd)?" we":"")+(+dd===+today?" today":"");
      dc.style.width=D.dayW+"px";
      dc.textContent = showNums ? dd.getDate() : (dd.getDay()===1 ? dd.getDate() : "");
      if(!showNums) dc.style.fontSize="9px";
      dys.appendChild(dc);
    }
    hr.appendChild(mon); if(wks) hr.appendChild(wks); hr.appendChild(dys); hrow.appendChild(hr);
    inner.appendChild(hrow);

    /* ---- body: column stripes + today line sit under the bars ---- */
    var body=document.createElement("div"); body.className="gt-body";
    var cols=document.createElement("div"); cols.className="gt-cols";
    cols.style.left=leftW+"px"; cols.style.width=W+"px";
    for(var j=0;j<rg.days;j++){
      var cd=addDays(rg.from,j);
      var gl=document.createElement("div"); gl.className="gt-gl";      // real elements, not a gradient:
      gl.style.left=(j*D.dayW)+"px"; cols.appendChild(gl);             // html2canvas drops repeating gradients
      if(isWeekend(cd)){
        var we=document.createElement("div"); we.className="gt-we";
        we.style.left=(j*D.dayW)+"px"; we.style.width=D.dayW+"px"; cols.appendChild(we);
      }
    }
    var ti=daysBetween(rg.from,today);
    if(ti>=0 && ti<rg.days){
      var tl=document.createElement("div"); tl.className="gt-today";
      tl.style.left=(ti*D.dayW)+"px"; tl.style.width=D.dayW+"px"; tl.title="Today";
      cols.appendChild(tl);
    }
    body.appendChild(cols);

    if(!vis.length){
      var empty=document.createElement("div"); empty.className="gt-empty";
      empty.textContent="No tasks in the selected rows / months.";
      body.appendChild(empty);
    }

    vis.forEach(function(it){
      var row=document.createElement("div"); row.className="gt-row gs-"+it.status; row.dataset.id=it.id;
      var L=document.createElement("div"); L.className="gt-l"; L.style.width=leftW+"px";
      L.dataset.jump=it.id;
      var s=iStart(it), e=iEnd(it), single=+s===+e;
      L.innerHTML='<span class="gt-c gt-name" title="'+esc(it.name)+'">'+
          (it.key?'<span class="gt-key">★</span> ':"")+esc(it.name||"(untitled)")+"</span>"+
        '<span class="gt-c gt-d">'+nice(s)+"</span>"+
        '<span class="gt-c gt-d">'+nice(e)+"</span>"+
        '<span class="gt-c gt-st"><span class="gt-pill gs-'+it.status+'" data-nojump="1" data-id="'+esc(it.id)+'" title="Click to change status">'+
          SG[it.status]+" "+STATUS_LABEL[it.status]+"</span></span>";
      row.appendChild(L);

      var R=document.createElement("div"); R.className="gt-r"; R.style.width=W+"px";
      var segs=segments(it), cutL=false, cutR=false;
      segs=segs.filter(function(sg){ return sg.to>=rg.from && sg.from<=rg.to; }).map(function(sg,i,arr){
        var o={from:sg.from,to:sg.to};
        if(o.from<rg.from){ o.from=rg.from; if(i===0) cutL=true; }
        if(o.to>rg.to){ o.to=rg.to; if(i===arr.length-1) cutR=true; }
        return o; });
      segs.forEach(function(sg,k){
        var x=daysBetween(rg.from,sg.from)*D.dayW, len=daysBetween(sg.from,sg.to)+1;
        var bar=document.createElement("div"); bar.className="gt-bar gs-"+it.status;
        bar.dataset.id=it.id; bar.dataset.jump=it.id;
        if(k===0 && !cutL) bar.dataset.first="1";
        if(k===segs.length-1 && !cutR) bar.dataset.last="1";
        bar.style.left=(x+1)+"px"; bar.style.width=(len*D.dayW-2)+"px";
        bar.style.height=D.barH+"px"; bar.style.top=Math.round((D.rowH-D.barH)/2)+"px";
        barStyle(bar,it);
        if(opts.canResize!==false){                       // visible grab handles on the draggable ends
          var gw=Math.min(10, Math.floor((len*D.dayW-2)/3))+"px";
          if(bar.dataset.first){ var gl=document.createElement("span"); gl.className="gt-grip l"; gl.style.width=gw; bar.appendChild(gl); }
          if(bar.dataset.last){ var gr=document.createElement("span"); gr.className="gt-grip r"; gr.style.width=gw; bar.appendChild(gr); }
        }
        bar.title=it.name+"\n"+nice(s)+(single?"":" – "+nice(e))+" · "+STATUS_LABEL[it.status];
        // date caption on the longest segment only, so it never repeats
        var txt=nice(s)+(single?"":" – "+nice(e));
        if(opts.showDates && k===longest(segs) && txt.length*D.fs*0.62+12 <= len*D.dayW-4){
          var cap=document.createElement("span"); cap.className="gt-cap";
          cap.textContent=txt; bar.appendChild(cap);
        }
        R.appendChild(bar);
      });
      row.appendChild(R); body.appendChild(row);
    });

    inner.appendChild(body); scroll.appendChild(inner); wrap.appendChild(scroll);
    target.appendChild(wrap);
    pruneSel(items);
    if(opts.noSelection) { /* export: no selection chrome */ } else markSel(wrap);

    // open on today (or the first task) rather than the far left edge
    if(opts.scrollToToday!==false){
      var focus = (ti>=0&&ti<rg.days) ? ti : 0;
      scroll.scrollLeft=Math.max(0, focus*D.dayW-120);
    } else { scroll.scrollLeft=keepL; scroll.scrollTop=keepT; }
    return wrap;
  }

  function longest(segs){
    var b=0, bl=-1;
    segs.forEach(function(s,i){ var l=daysBetween(s.from,s.to); if(l>bl){ bl=l; b=i; } });
    return b;
  }

  /* ---------- interaction ------------------------------------------------
   * One delegated controller on the persistent root, so it survives every
   * re-render. Selection lives at module level for the same reason.
   *
   *  - drag a bar to move it, an end to resize it (Esc cancels)
   *  - Ctrl/Shift-click bars or names to multi-select; dragging any selected
   *    bar moves the whole selection together
   *  - drag across empty cells in a row to create a task (named in a popup)
   *  - right-click a bar/name: edit name, colour, status, delete, jump to Excel
   *  - right-click empty timeline: add a named task on that date
   *  - hover card; click a status pill to cycle it
   */
  var sel={};                                   // id -> true
  function selIds(){ return Object.keys(sel); }
  function markSel(root){
    var ids=sel, n=0;
    root.querySelectorAll(".gt-row").forEach(function(r){
      var on=!!ids[r.dataset.id]; r.classList.toggle("gt-sel",on); if(on) n++; });
    root.querySelectorAll(".gt-bar").forEach(function(b){ b.classList.toggle("gt-sel",!!ids[b.dataset.id]); });
    var info=root.querySelector(".gt-selinfo");
    if(info){
      info.style.display = selIds().length ? "" : "none";
      info.innerHTML = selIds().length
        ? '<b>'+selIds().length+' selected</b> — drag any selected bar to move them together · '+
          '<a href="#" data-clear="1">Clear (Esc)</a>' : "";
    }
  }
  function pruneSel(rootItems){
    var have={}; rootItems.forEach(function(it){ have[it.id]=1; });
    Object.keys(sel).forEach(function(k){ if(!have[k]) delete sel[k]; });
  }

  var NEXT={ Pending:"Ongoing", Ongoing:"Done", Done:"Pending" };
  var EDGE=10;

  function enableDrag(root, opts){
    opts=opts||{};
    var canResize=opts.canResize||function(){ return true; };
    var drag=null, make=null, tip=null, pop=null, hoverEl=null, hoverT=null;

    function find(id){ var f=null; (opts.items?opts.items():[]).some(function(x){
      if(x.id===id){ f=x; return true; } }); return f; }
    function wrapEl(){ return root.querySelector(".gt"); }

    /* ---- small helpers ---- */
    function showTip(x,y,t){
      if(!tip){ tip=document.createElement("div"); tip.className="dragtip"; document.body.appendChild(tip); }
      tip.textContent=t; tip.style.left=(x+14)+"px"; tip.style.top=(y+16)+"px";
    }
    function hideTip(){ if(tip){ tip.remove(); tip=null; } }
    function hideHover(){ clearTimeout(hoverT); if(hoverEl){ hoverEl.remove(); hoverEl=null; } }
    function label(r){ var a=parseD(r.start), b=r.end?parseD(r.end):null;
      return nice(a)+(b?" – "+nice(b):"")+" · "+(b?daysBetween(a,b)+1:1)+(b&&daysBetween(a,b)>0?" days":" day"); }
    function suppress(){ global.Gantt._suppressClick=true; }

    /* the date under pixel x within a given row's timeline */
    function dateAtX(rEl, x){
      var w=wrapEl(), dayW=+w.dataset.dayw, rect=rEl.getBoundingClientRect();
      var days=Math.round(rect.width/dayW);
      var idx=Math.max(0, Math.min(days-1, Math.floor((x-rect.left)/dayW)));
      return addDays(parseD(w.dataset.from), idx);
    }

    /* ---- editor / creator popup (re-uses the calendar's .cal-pop look) ---- */
    function closePop(){
      document.removeEventListener("mousedown", outside, true);
      if(pop&&pop.parentNode) pop.parentNode.removeChild(pop);
      pop=null;
    }
    function outside(e){ if(pop&&!pop.contains(e.target)) closePop(); }
    function openPop(anchorRect, cfg){
      closePop(); hideHover();
      var W=300; pop=document.createElement("div"); pop.className="cal-pop";
      pop.innerHTML=
        '<div class="cal-pop-t">'+esc(cfg.title)+'</div>'+
        '<input type="text" class="cal-pop-i" placeholder="Task or milestone name">'+
        (cfg.color?'<label class="cal-pop-c"><span>Colour</span><input type="color" class="cal-pop-col" value="'+esc(cfg.color)+'"></label>':"")+
        (cfg.duration?'<label class="cal-pop-c"><span>Duration</span><input type="number" min="1" step="1" class="cal-pop-dur" value="'+cfg.duration+'"> <span style="text-transform:none;letter-spacing:0">days</span></label>':"")+
        (cfg.status?'<label class="cal-pop-c"><span>Status</span><select class="cal-pop-st">'+
          STATUSES.map(function(s){ return '<option value="'+s+'"'+(s===cfg.status?" selected":"")+'>'+STATUS_LABEL[s]+"</option>"; }).join("")+
          "</select></label>":"")+
        '<div class="cal-pop-r">'+
          (cfg.del?'<button class="cal-pop-b ghost danger" data-a="delete">Delete</button>':"")+
          (cfg.excel?'<button class="cal-pop-b ghost" data-a="excel">⤢ Excel</button>':"")+
          '<span class="cal-pop-sp"></span>'+
          '<button class="cal-pop-b" data-a="cancel">Cancel</button>'+
          '<button class="cal-pop-b primary" data-a="save">Save</button></div>';
      document.body.appendChild(pop);
      var vw=window.innerWidth||1000, vh=window.innerHeight||800;
      var left=Math.min(Math.max(8,anchorRect.left), vw-W-8), top=anchorRect.bottom+6;
      if(top+pop.offsetHeight>vh) top=Math.max(8, anchorRect.top-pop.offsetHeight-6);
      pop.style.left=left+"px"; pop.style.top=top+"px"; pop.style.width=W+"px";
      var inp=pop.querySelector(".cal-pop-i"); inp.value=cfg.value||""; inp.focus();
      try{ inp.setSelectionRange(0,inp.value.length,"backward"); }catch(e){ inp.select(); }
      function commit(save){
        var colEl=pop.querySelector(".cal-pop-col"), stEl=pop.querySelector(".cal-pop-st"),
            duEl=pop.querySelector(".cal-pop-dur");
        var v=inp.value, col=colEl?colEl.value:null, st=stEl?stEl.value:null,
            du=duEl?parseInt(duEl.value,10):null;
        closePop(); if(save && cfg.save) cfg.save(v, col, st, du);
      }
      inp.addEventListener("keydown",function(e){
        if(e.key==="Enter"){ e.preventDefault(); commit(true); }
        else if(e.key==="Escape"){ e.preventDefault(); e.stopPropagation(); commit(false); }
      });
      pop.addEventListener("mousedown",function(e){ e.stopPropagation(); });
      pop.addEventListener("click",function(e){
        var a=e.target.getAttribute&&e.target.getAttribute("data-a"); if(!a) return;
        if(a==="save") commit(true);
        else if(a==="cancel") commit(false);
        else if(a==="excel"){ closePop(); if(cfg.excel) cfg.excel(); }
        else if(a==="delete"){            // two clicks, so a misclick can't delete a row
          if(e.target.dataset.armed){ closePop(); if(cfg.del) cfg.del(); }
          else { e.target.dataset.armed="1"; e.target.textContent="Sure? Delete"; }
        }
      });
      setTimeout(function(){ document.addEventListener("mousedown", outside, true); },0);
    }

    /* ---- hover card ---- */
    root.addEventListener("mouseover",function(e){
      var b=e.target.closest&&e.target.closest(".gt-bar"); if(!b||drag||make) return;
      var x=e.clientX, y=e.clientY;
      clearTimeout(hoverT);
      hoverT=setTimeout(function(){
        var it=find(b.dataset.id); if(!it) return;
        hideHover();
        var s=parseD(it.start), en=it.end?parseD(it.end):null;
        var when=nice(s)+((en&&en>s)?" → "+nice(en):"");
        var days=(en&&en>s)?(daysBetween(s,en)+1)+" days":"";
        var box=document.createElement("div"); box.className="hovercard";
        box.innerHTML='<div class="hc-t">'+(it.key?"★ ":"")+esc(it.name||"(untitled)")+'</div>'+
          '<div class="hc-m">'+esc(when)+(days?'<span class="hc-s"> · '+days+'</span>':"")+
          '<span class="hc-s"> · '+esc(STATUS_LABEL[it.status]||it.status)+'</span>'+
          (it.async?'<span class="hc-s"> · async</span>':"")+'</div>'+
          (it.notes?'<div class="hc-n">'+esc(it.notes)+'</div>':"");
        document.body.appendChild(box);
        var vw=window.innerWidth||1000, vh=window.innerHeight||800;
        var left=Math.min(x+14, vw-box.offsetWidth-10), top=y+18;
        if(top+box.offsetHeight>vh) top=Math.max(8,y-box.offsetHeight-12);
        box.style.left=Math.max(8,left)+"px"; box.style.top=top+"px"; hoverEl=box;
      },160);
    });
    root.addEventListener("mouseout",function(e){
      if(e.target.closest&&e.target.closest(".gt-bar")) hideHover(); });
    root.addEventListener("mousedown", hideHover, true);
    root.addEventListener("scroll", hideHover, true);

    /* ---- status pill: click to cycle ---- */
    root.addEventListener("click",function(e){
      var c=e.target.closest&&e.target.closest("[data-clear]");
      if(c){ e.preventDefault(); sel={}; markSel(root); return; }
      var pill=e.target.closest&&e.target.closest(".gt-pill"); if(!pill) return;
      var it=find(pill.dataset.id); if(!it||!opts.onStatus) return;
      opts.onStatus(it.id, NEXT[it.status]||"Pending");
    });

    /* ---- right-click ---- */
    root.addEventListener("contextmenu",function(e){
      var tgt=e.target.closest&&e.target.closest("[data-jump]");
      if(tgt){
        var it=find(tgt.dataset.jump); if(!it) return;
        e.preventDefault();
        openPop(tgt.getBoundingClientRect(),{
          title:"Edit task", value:it.name, color:it.color||"#2e86c1", status:it.status,
          duration: canResize() ? (it.end&&it.end>it.start ? daysBetween(parseD(it.start),parseD(it.end))+1 : 1) : 0,
          save:function(v,col,st,du){
            var cur=(it.end&&it.end>it.start)?daysBetween(parseD(it.start),parseD(it.end))+1:1;
            if(du && du>0 && du!==cur && opts.onEdit)       // typed duration -> new end date
              opts.onEdit(it.id, it.start, du===1?"":fmtISO(addDays(parseD(it.start),du-1)));
            if(v!==it.name && opts.onRename) opts.onRename(it.id,v);
            if(col && col.toLowerCase()!==String(it.color||"").toLowerCase() && opts.onColor) opts.onColor(it.id,col);
            if(st && st!==it.status && opts.onStatus) opts.onStatus(it.id,st);
          },
          del:opts.onDelete?function(){ opts.onDelete(it.id); }:null,
          excel:opts.onSelect?function(){ opts.onSelect(it.id); }:null });
        return;
      }
      var r=e.target.closest&&e.target.closest(".gt-r");
      if(r&&opts.onAdd){
        e.preventDefault();
        var d=dateAtX(r,e.clientX);
        openPop({left:e.clientX,right:e.clientX,top:e.clientY,bottom:e.clientY},{
          title:"New task on "+nice(d), value:"",
          save:function(v){ if(v.trim()) opts.onAdd(fmtISO(d),"",v.trim()); } });
      }
    });

    /* ---- mouse down: bar (move/resize/select) or empty cells (create) ---- */
    function zone(bar,x){
      if(!canResize()) return "move";
      var r=bar.getBoundingClientRect();
      var edge=Math.min(EDGE, r.width/3);                 // narrow bars keep a middle to grab
      if(bar.dataset.first && (x-r.left)<=edge) return "left";
      if(bar.dataset.last && (r.right-x)<=edge) return "right";
      return "move";
    }
    root.addEventListener("mousemove",function(e){
      if(drag||make) return;
      var bar=e.target.closest&&e.target.closest(".gt-bar");
      if(bar) bar.style.cursor = zone(bar,e.clientX)==="move" ? "grab" : "ew-resize";
      root.style.cursor = (!bar && e.target.closest&&e.target.closest(".gt-r")) ? "crosshair" : "";
    });

    root.addEventListener("mousedown",function(ev){
      if(ev.button!==0) return;
      if(pop) return;
      var multi=ev.ctrlKey||ev.metaKey||ev.shiftKey;
      var name=ev.target.closest&&ev.target.closest(".gt-l[data-jump]");
      var bar=ev.target.closest&&ev.target.closest(".gt-bar");
      if(name&&!ev.target.closest(".gt-pill")&&multi){
        ev.preventDefault(); suppress();
        var id=name.dataset.jump; if(sel[id]) delete sel[id]; else sel[id]=true; markSel(root); return;
      }
      if(bar){
        var it=find(bar.dataset.id); if(!it) return;
        if(multi){ ev.preventDefault(); suppress();
          if(sel[it.id]) delete sel[it.id]; else sel[it.id]=true; markSel(root); return; }
        var mode=zone(bar,ev.clientX);
        // dragging a selected bar moves the whole selection; anything else is just this bar
        var group = (mode==="move" && sel[it.id] && selIds().length>1) ? selIds() : [it.id];
        if(!sel[it.id]){ sel={}; markSel(root); }
        var wrap=wrapEl();
        var bars={}, orig={};
        group.forEach(function(gid){
          bars[gid]=[].slice.call(root.querySelectorAll('.gt-bar[data-id="'+gid+'"]'));
          orig[gid]=bars[gid].map(function(b){ return {l:b.style.left,w:b.style.width}; });
        });
        drag={ id:it.id, mode:mode, x0:ev.clientX, moved:false, dayW:+wrap.dataset.dayw,
               delta:0, group:group, bars:bars, orig:orig };
        ev.preventDefault(); return;
      }
      var cell=ev.target.closest&&ev.target.closest(".gt-r");
      if(cell && opts.onAdd){
        ev.preventDefault();
        var d0=dateAtX(cell,ev.clientX), ghost=document.createElement("div");
        ghost.className="gt-ghost"; cell.appendChild(ghost);
        make={ cell:cell, d0:d0, d1:d0, ghost:ghost, moved:false, x0:ev.clientX };
        paintGhost();
        if(!multi && selIds().length){ sel={}; markSel(root); }
      }
    });
    function paintGhost(){
      var w=wrapEl(), dayW=+w.dataset.dayw, from=parseD(w.dataset.from);
      var lo=make.d0<make.d1?make.d0:make.d1, hi=make.d0<make.d1?make.d1:make.d0;
      make.lo=lo; make.hi=hi;
      make.ghost.style.left=(daysBetween(from,lo)*dayW)+"px";
      make.ghost.style.width=((daysBetween(lo,hi)+1)*dayW)+"px";
    }

    function resultFor(id, mode, delta){
      var it=find(id), s=parseD(it.start), e=it.end?parseD(it.end):null;
      if(mode==="move") return { start:fmtISO(addDays(s,delta)), end:e?fmtISO(addDays(e,delta)):"" };
      if(mode==="left"){ var end=e||s, ns=addDays(s,delta); if(ns>end) ns=end;
        return { start:fmtISO(ns), end:it.end||"" }; }
      var ne=addDays(e||s,delta); if(ne<s) ne=s;
      return { start:it.start, end:+ne===+s?"":fmtISO(ne) };
    }
    function resetBars(d){
      d.group.forEach(function(gid){ d.bars[gid].forEach(function(b,i){
        b.style.transform=""; b.style.left=d.orig[gid][i].l; b.style.width=d.orig[gid][i].w;
        b.classList.remove("dragging"); }); });
    }

    document.addEventListener("mousemove",function(ev){
      if(make){
        if(Math.abs(ev.clientX-make.x0)>3) make.moved=true;
        var d=dateAtX(make.cell,ev.clientX);
        if(+d!==+make.d1){ make.d1=d; paintGhost(); }
        showTip(ev.clientX,ev.clientY,nice(make.lo)+(+make.lo!==+make.hi?" – "+nice(make.hi):""));
        return;
      }
      if(!drag) return;
      var dx=ev.clientX-drag.x0;
      if(!drag.moved && Math.abs(dx)<4) return;
      drag.moved=true;
      var delta=Math.round(dx/drag.dayW); drag.delta=delta;
      var px=delta*drag.dayW;
      resetBars(drag);
      drag.group.forEach(function(gid){
        var bs=drag.bars[gid], o=drag.orig[gid];
        bs.forEach(function(b){ b.classList.add("dragging"); });
        if(drag.mode==="move") bs.forEach(function(b){ b.style.transform="translateX("+px+"px)"; });
        else if(drag.mode==="left"){
          bs[0].style.left=(parseFloat(o[0].l)+px)+"px";
          bs[0].style.width=Math.max(drag.dayW-2,parseFloat(o[0].w)-px)+"px";
        } else { var li=bs.length-1;
          bs[li].style.width=Math.max(drag.dayW-2,parseFloat(o[li].w)+px)+"px"; }
      });
      var r=resultFor(drag.id,drag.mode,delta);
      showTip(ev.clientX,ev.clientY,(drag.group.length>1?drag.group.length+" tasks · ":"")+
        (drag.group.length>1? (delta>0?"+":"")+delta+" days" : label(r)));
      var ft=drag.bars[drag.id]&&drag.bars[drag.id][0]; if(ft) ft.style.cursor = drag.mode==="move"?"grabbing":"ew-resize";
    });

    document.addEventListener("mouseup",function(ev){
      if(make){
        var m=make; make=null; hideTip();
        if(m.ghost.parentNode) m.ghost.parentNode.removeChild(m.ghost);
        if(!m.moved || +m.lo===+m.hi) return;          // a plain click only clears the selection
        suppress();
        var cell=m.cell.getBoundingClientRect(), w=wrapEl(), dayW=+w.dataset.dayw, from=parseD(w.dataset.from);
        var ar={ left:cell.left+daysBetween(from,m.lo)*dayW, right:cell.left+(daysBetween(from,m.hi)+1)*dayW,
                 top:cell.top, bottom:cell.bottom };
        openPop(ar,{ title:"New task · "+nice(m.lo)+" – "+nice(m.hi), value:"",
          save:function(v){ opts.onAdd(fmtISO(m.lo), fmtISO(m.hi), (v||"").trim()); } });
        return;
      }
      if(!drag) return;
      var d=drag; drag=null; hideTip();
      if(!d.moved) return;                              // plain click: click→select runs
      suppress();
      if(d.delta===0){ resetBars(d); return; }
      if(d.group.length>1){
        var moves=d.group.map(function(gid){ var r=resultFor(gid,"move",d.delta);
          return { id:gid, start:r.start, end:r.end }; });
        if(opts.onMoveMany) opts.onMoveMany(moves);
        return;
      }
      var r=resultFor(d.id,d.mode,d.delta);
      if(opts.onEdit) opts.onEdit(d.id, r.start, r.end);
    });

    document.addEventListener("keydown",function(ev){
      if(ev.key!=="Escape") return;
      if(drag){ resetBars(drag); drag=null; hideTip(); return; }
      if(make){ if(make.ghost.parentNode) make.ghost.parentNode.removeChild(make.ghost); make=null; hideTip(); return; }
      if(pop){ closePop(); return; }
      if(selIds().length){ sel={}; markSel(root); }
    });
  }

  function scrollToToday(root){
    var sc=root.querySelector(".gt-scroll"), t=root.querySelector(".gt-today");
    if(!sc||!t) return false;
    sc.scrollLeft=Math.max(0, t.offsetLeft - 120);
    return true;
  }

  global.Gantt = { render:render, clearSelection:function(){ sel={}; }, scrollToToday:scrollToToday, enableDrag:enableDrag, summary:summary,
                   STATUSES:STATUSES, DENSITY:DENSITY };
})(window);
