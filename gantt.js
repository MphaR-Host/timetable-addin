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
      cell.textContent = n*D.dayW<70 ? MON[d.getMonth()].slice(0,3) : label;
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
      var row=document.createElement("div"); row.className="gt-row gs-"+it.status;
      var L=document.createElement("div"); L.className="gt-l"; L.style.width=leftW+"px";
      L.dataset.jump=it.id;
      var s=iStart(it), e=iEnd(it), single=+s===+e;
      L.innerHTML='<span class="gt-c gt-name" title="'+esc(it.name)+'">'+
          (it.key?'<span class="gt-key">★</span> ':"")+esc(it.name||"(untitled)")+"</span>"+
        '<span class="gt-c gt-d">'+nice(s)+"</span>"+
        '<span class="gt-c gt-d">'+nice(e)+"</span>"+
        '<span class="gt-c gt-st"><span class="gt-pill gs-'+it.status+'">'+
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

  /* ---------- drag to move / resize -------------------------------------- */
  var EDGE=7;
  function enableDrag(root, opts){
    opts=opts||{};
    var canResize=opts.canResize||function(){ return true; };
    var drag=null, tip=null;

    function find(id){ var f=null; (opts.items?opts.items():[]).some(function(x){
      if(x.id===id){ f=x; return true; } }); return f; }
    function showTip(x,y,t){
      if(!tip){ tip=document.createElement("div"); tip.className="dragtip"; document.body.appendChild(tip); }
      tip.textContent=t; tip.style.left=(x+14)+"px"; tip.style.top=(y+16)+"px";
    }
    function hideTip(){ if(tip){ tip.remove(); tip=null; } }

    function zone(bar,x){
      if(!canResize()) return "move";
      var r=bar.getBoundingClientRect();
      if(bar.dataset.first && (x-r.left)<=EDGE) return "left";
      if(bar.dataset.last && (r.right-x)<=EDGE) return "right";
      return "move";
    }
    function result(delta){
      var s=parseD(drag.os), e=drag.oe?parseD(drag.oe):null;
      if(drag.mode==="move")
        return { start:fmtISO(addDays(s,delta)), end:e?fmtISO(addDays(e,delta)):"" };
      if(drag.mode==="left"){
        var end=e||s, ns=addDays(s,delta); if(ns>end) ns=end;
        return { start:fmtISO(ns), end:drag.oe };
      }
      var ne=addDays(e||s,delta); if(ne<s) ne=s;
      return { start:drag.os, end:+ne===+s?"":fmtISO(ne) };
    }
    function label(r){ var a=parseD(r.start), b=r.end?parseD(r.end):null;
      return nice(a)+(b?" – "+nice(b):""); }

    root.addEventListener("mousemove",function(ev){
      if(drag) return;
      var bar=ev.target.closest&&ev.target.closest(".gt-bar");
      root.style.cursor = bar ? (zone(bar,ev.clientX)==="move"?"grab":"ew-resize") : "";
    });

    root.addEventListener("mousedown",function(ev){
      if(ev.button!==0) return;
      var bar=ev.target.closest&&ev.target.closest(".gt-bar");
      if(!bar) return;
      var it=find(bar.dataset.id); if(!it) return;
      var wrap=root.querySelector(".gt");
      var all=[].slice.call(root.querySelectorAll('.gt-bar[data-id="'+bar.dataset.id+'"]'));
      drag={ id:it.id, mode:zone(bar,ev.clientX), x0:ev.clientX, moved:false,
             os:it.start, oe:it.end||"", dayW:+wrap.dataset.dayw, delta:0, bars:all,
             orig:all.map(function(b){ return {l:b.style.left,w:b.style.width}; }) };
      ev.preventDefault();
    });

    document.addEventListener("mousemove",function(ev){
      if(!drag) return;
      var dx=ev.clientX-drag.x0;
      if(!drag.moved && Math.abs(dx)<4) return;
      drag.moved=true;
      var delta=Math.round(dx/drag.dayW);
      drag.delta=delta;
      var first=drag.bars[0], last=drag.bars[drag.bars.length-1], px=delta*drag.dayW;
      drag.bars.forEach(function(b,i){ b.style.left=drag.orig[i].l; b.style.width=drag.orig[i].w;
        b.style.transform=""; b.classList.add("dragging"); });
      if(drag.mode==="move") drag.bars.forEach(function(b){ b.style.transform="translateX("+px+"px)"; });
      else if(drag.mode==="left"){
        first.style.left=(parseFloat(drag.orig[0].l)+px)+"px";
        first.style.width=Math.max(drag.dayW-2,parseFloat(drag.orig[0].w)-px)+"px";
      } else {
        var li=drag.bars.length-1;
        last.style.width=Math.max(drag.dayW-2,parseFloat(drag.orig[li].w)+px)+"px";
      }
      showTip(ev.clientX,ev.clientY,label(result(delta)));
    });

    document.addEventListener("mouseup",function(){
      if(!drag) return;
      var d=drag; drag=null; hideTip();
      if(!d.moved) return;                                   // a plain click: let click→select run
      global.Gantt._suppressClick=true;
      if(d.delta===0){ d.bars.forEach(function(b,i){ b.style.transform="";
        b.style.left=d.orig[i].l; b.style.width=d.orig[i].w; b.classList.remove("dragging"); }); return; }
      var r=(function(){ drag=d; var x=result(d.delta); drag=null; return x; })();
      if(opts.onEdit) opts.onEdit(d.id, r.start, r.end);     // host re-renders from the sheet
    });

    document.addEventListener("keydown",function(ev){
      if(drag && ev.key==="Escape"){
        drag.bars.forEach(function(b,i){ b.style.transform=""; b.style.left=drag.orig[i].l;
          b.style.width=drag.orig[i].w; b.classList.remove("dragging"); });
        drag=null; hideTip();
      }
    });
  }

  function scrollToToday(root){
    var sc=root.querySelector(".gt-scroll"), t=root.querySelector(".gt-today");
    if(!sc||!t) return false;
    sc.scrollLeft=Math.max(0, t.offsetLeft - 120);
    return true;
  }

  global.Gantt = { render:render, scrollToToday:scrollToToday, enableDrag:enableDrag, summary:summary,
                   STATUSES:STATUSES, DENSITY:DENSITY };
})(window);
