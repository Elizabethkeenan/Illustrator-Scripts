#target illustrator
// Panelinator - v8. Self-contained launcher.
(function(){
 if(!app.documents.length){alert("Open a document first.");return;}
 var doc=app.activeDocument;
 var launcher=new Window("dialog","Panelinator");
 launcher.alignChildren="fill";
 launcher.add("button",undefined,"Panel Selected Side",{name:"ok"});
 var rasterButton=launcher.add("button",undefined,"Rasterize Template");
 launcher.add("button",undefined,"Cancel",{name:"cancel"});
 rasterButton.onClick=function(){launcher.close(2);};
 var task=launcher.show();
 if(task===2){rasterizeTemplate();return;}
 if(task!==1)return;

 function containsCutContour(item){
   var paths=contourPaths(item);
   for(var i=0;i<paths.length;i++){
     var path=paths[i];
     if((path.stroked && isCutSpot(path.strokeColor)) ||
        (path.filled && isCutSpot(path.fillColor)))return true;
   }
   if(item.typename==="GroupItem"){
     for(var j=0;j<item.pageItems.length;j++){
       var child=item.pageItems[j];
       if(child.parent===item && containsCutContour(child))return true;
     }
   }
   return false;
 }

 function rasterizeTemplate(){
   var selected=doc.selection;
   if(!selected || selected.length!==1 ||
      !/^(GroupItem|PathItem|CompoundPathItem)$/.test(selected[0].typename)){
     alert("Select one vector template with the Selection tool. Group its pieces if needed.");
     return;
   }

   var template=selected[0], duplicate=null, raster=null;
   try{
     if((template.typename==="PathItem" && template.clipping) ||
        template.parent.typename==="CompoundPathItem"){
       alert("Select the entire template or group.");
       return;
     }
     if(containsCutContour(template)){
       alert("This selection contains a CutContour. Select just the line drawing, with the cut path separate.");
       return;
     }
     var bounds=template.visibleBounds;
     if(!(bounds[2]>bounds[0] && bounds[1]>bounds[3])){
       alert("The selected template needs a positive width and height.");
       return;
     }

     var options=new RasterizeOptions();
     options.resolution=72;
     options.transparency=true;
     options.antiAliasingMethod=AntiAliasingMethod.ARTOPTIMIZED;

     duplicate=template.duplicate(template,ElementPlacement.PLACEBEFORE);
     raster=doc.rasterize(duplicate,bounds,options);
     duplicate=null;
     raster.move(template,ElementPlacement.PLACEBEFORE);
     raster.name=template.name || "Rasterized Template";
     doc.selection=null;
     raster.selected=true;
     template.remove();
   }catch(error){
     if(raster){try{raster.remove();}catch(_){}}
     if(duplicate){try{duplicate.remove();}catch(_){}}
     try{template.selected=true;}catch(_){}
     alert("Could not rasterize the template: "+error);
   }
 }

 var ctx={source:[],panels:[],clips:[],orig:[],cuts:[],bundles:[]};
 function contourPaths(it){
   if(it.typename==="PathItem")return [it];
   if(it.typename==="CompoundPathItem")return it.pathItems;
   return [];
 }
 function isCutSpot(color){
   return color.typename==="SpotColor" &&
     /^cut[\s_-]*contour(?:[\s_-]*[0-9]+)?$/i.test(
       color.spot.name.replace(/^\s+|\s+$/g,""));
 }
 function pickContour(candidates, source, count){
   var picker=new Window("dialog","Choose the master cut path");
   picker.alignChildren="fill";
   picker.add("statictext",undefined,count ? "Multiple CutContour paths found. Choose the cut for this side." :
     "No CutContour spot detected. Choose the cut path from your selection.");
   var choices=picker.add("listbox",undefined,[]);
   choices.preferredSize=[610,220];
   for(var i=0;i<candidates.length;i++){
     var item=candidates[i], path=contourPaths(item)[0], b=item.geometricBounds;
     var color=path.stroked ? path.strokeColor : path.fillColor;
     var description=color.typename;
     if(description==="SpotColor")description=color.spot.name;
     else if(description==="CMYKColor")description="CMYK "+[color.cyan,color.magenta,color.yellow,color.black].join("/");
     else if(description==="RGBColor")description="RGB "+[color.red,color.green,color.blue].join("/");
     choices.add("item",(item.name || item.typename)+" | "+(path.stroked ? "Stroke: " : "Fill: ")+description+
       " | "+Math.round(b[2]-b[0])+" × "+Math.round(b[1]-b[3])+" pt");
   }
   var buttons=picker.add("group");
   var use=buttons.add("button",undefined,"Use this cut",{name:"ok"});
   buttons.add("button",undefined,"Cancel",{name:"cancel"});
   use.enabled=false;
   choices.onChange=function(){
     use.enabled=!!choices.selection;
     if(!choices.selection)return;
     doc.selection=null;
     candidates[choices.selection.index].selected=true;
     app.redraw();
   };
   try{
     if(picker.show()===1 && choices.selection)return candidates[choices.selection.index];
   }finally{
     doc.selection=source;
     app.redraw();
   }
   return null;
 }
 function rootLayer(it){var l=it.layer;while(l.parent.typename==="Layer")l=l.parent;return l;}
 function uniqueName(base){var n=base,k=2;while(true){try{doc.layers.getByName(n);n=base+"_"+k++;}catch(e){return n;}}}
 var sel=doc.selection;
 if(!sel||!sel.length){alert("Select the side artwork together with its CutContour first.");return;}
 var matches=[],candidates=[],art=[],originalSelection=[],ml=null;
 function scan(it){
   if(it.hidden || it.locked)return;
   if(it.typename==="GroupItem"){
     for(var i=0;i<it.pageItems.length;i++){
       var child=it.pageItems[i];
       if(child.parent===it)scan(child);
     }
     return;
   }
   if(it.typename==="PathItem" && it.parent.typename==="CompoundPathItem")it=it.parent;
   if(it.hidden || it.locked)return;
   var paths=contourPaths(it), tagged=false, painted=false;
   if(!paths.length)return;
   for(var j=0;j<paths.length;j++){
     var path=paths[j];
     if(!path.closed || path.clipping || path.guides)return;
     if(path.stroked || path.filled)painted=true;
     if((path.stroked && isCutSpot(path.strokeColor)) ||
        (path.filled && isCutSpot(path.fillColor)))tagged=true;
   }
   if(!painted)return;
   for(var k=0;k<candidates.length;k++)if(candidates[k]===it)return;
   candidates.push(it);
   if(tagged)matches.push(it);
 }
 try{
   for(var i=0;i<sel.length;i++){
     var it=sel[i],root=rootLayer(it);
     originalSelection.push(it);
     if(/^(MASTER(?:[ _-]|$)|__BUNDLED_|__CUT_WORK_|__TEMP_CUT_|__PANELS_BUNDLED__|Panel_[0-9]+$)/i.test(root.name)){
       alert("Selection includes a master or processed panel layer: "+root.name);return;
     }
     if(it.typename==="PathItem" && it.parent.typename==="CompoundPathItem")it=it.parent;
     var alreadySelected=false;
     for(var j=0;j<ctx.source.length;j++)if(ctx.source[j]===it)alreadySelected=true;
     if(!alreadySelected){ctx.source.push(it);scan(it);}
   }
 }catch(e){alert("Could not read selected artwork: "+e);return;}
 if(!candidates.length){
   alert("No closed cut path found in the selection. Unlock and show the contour, then select it with the side artwork. Open paths, guides, and clipping masks are skipped.");
   return;
 }
 ctx.master=matches.length===1 ? matches[0] :
   pickContour(matches.length ? matches : candidates,originalSelection,matches.length);
 if(!ctx.master)return;
 for(var i=0;i<ctx.source.length;i++){
   var it=ctx.source[i];
   if(it===ctx.master || (it.typename==="PathItem" && it.parent===ctx.master))continue;
   art.push(it);
 }
 if(!art.length){alert("Select the side artwork along with its CutContour.");return;}
 // Retain the complete original selection for original panel sizing and duplication.
 var dlg=new Window("dialog","Panelinator - v8");dlg.alignChildren="fill";
 dlg.add("statictext",undefined,"Master cut selected. Name this side:");
 var dd=dlg.add("dropdownlist",undefined,["Driver","Passenger","Rear","Hood","Front","Roof","Other"]);dd.selection=0;
 var custom=dlg.add("edittext",undefined,"Driver");custom.characters=24;
 dd.onChange=function(){custom.text=dd.selection.text==="Other"?"":dd.selection.text;};
 var bleed=dlg.add("checkbox",undefined,"Extend print clips for bleed");bleed.value=true;
 dlg.add("statictext",undefined,"Creates a separate master and bundled layer for this side.");
 var buttons=dlg.add("group");buttons.add("button",undefined,"Run",{name:"ok"});buttons.add("button",undefined,"Cancel",{name:"cancel"});
 if(dlg.show()!==1)return;
 var side=custom.text.replace(/^\s+|\s+$/g,"").replace(/[^a-z0-9_-]+/gi,"_").toUpperCase();
 if(!side){alert("Enter a side name.");return;}
 var masterName=uniqueName("MASTER_"+side);
 ctx.bundleName=uniqueName("__BUNDLED_"+side+"__");
 ctx.cutName=uniqueName("__CUT_WORK_"+side+"__");ctx.tempName=uniqueName("__TEMP_CUT_"+side+"__");
 var stage="Paneler";
 try{
   var originalName=ctx.master.name;
   ctx.masterMarker="__PanelinatorMaster_"+new Date().getTime()+"_"+Math.random();
   try{
     ctx.master.name=ctx.masterMarker;
     runPaneler();
   }finally{
     ctx.master.name=originalName;
   }
   if(!ctx.panelOK||!ctx.panels.length)return;
   stage="Create named master";
   // Only after panel generation succeeds, move the original selected contour.
   // Its geometry stays in document coordinates; the panel copies are cleaned by runCuts.
   doc.selection=null;
   ml=doc.layers.add();ml.name=masterName;
   ctx.master.move(ml,ElementPlacement.PLACEATEND);
   stage="Cut generator";runCuts();if(!ctx.cutOK){alert("Stopped before bundling. Original master and other sides are unchanged. Inspect current panel/cut layers.");return;}
   stage="Bundler";runBundle();if(!ctx.bundleOK){alert("Bundling did not finish.");return;}
   if(bleed.value){stage="Bleed";runBleed();}
   alert("Finished: "+ctx.bundleName+"\nMaster preserved: "+ml.name);
 }catch(e){alert("Stopped at "+stage+"\n"+e+"\nLine: "+e.line);}

function runPaneler(){

  if (app.documents.length === 0) { alert("Open a document first."); return; }
  var doc = app.activeDocument;

  // --- units & helpers ---
  var PT = 72, SF = 1; try { if (doc.scaleFactor) SF = doc.scaleFactor; } catch (e) {}
  function IN(v)   { return (v * PT) / SF; }
  function TOIN(u) { return (u * SF) / PT; }
  function f3(x)   { return (Math.round(x * 1000) / 1000).toFixed(3); }
  function clamp(x,a,b){ return Math.max(a, Math.min(b, x)); }

  var DEFAULT_N = 5, DEFAULT_OVL = 0.5, DEFAULT_GAP = 1.0, MIN_STEP = 0.01;

  var cutBounds = ctx.master.geometricBounds.slice(0);
  if (!(cutBounds[2] > cutBounds[0] && cutBounds[1] > cutBounds[3])) {
    alert("The selected cut path needs a positive width and height.");
    return;
  }

  // overlay drawing
  function ensureOverlayTop(){
    var l; try { l = doc.layers.getByName("__PANEL_PREVIEW__"); } catch(e){ l = doc.layers.add(); l.name = "__PANEL_PREVIEW__"; }
    l.locked = false; l.visible = true; l.printable = false; try{ l.zOrder(ZOrderMethod.BRINGTOFRONT); }catch(_){}
    for (var i=l.pageItems.length-1;i>=0;i--){ try{ l.pageItems[i].remove(); }catch(_){ } }
    return l;
  }
  var overlay = ensureOverlayTop(), rectRefs=[], labelRefs=[];
  function rgb(r,g,b){ var c=new RGBColor(); c.red=r; c.green=g; c.blue=b; return c; }
  var pal=[[24,144,255],[255,171,0],[125,211,91],[244,63,94],[156,105,255],[255,204,92],[77,182,172],[255,112,67]];
  
  function addOutlineFromMask(mask, clipGrp, strokeW){
    // Disabled: user does not want an outline path created.
    return;
  }


function _boundsNear(a,b,t){
    return Math.abs(a[0]-b[0])<=t && Math.abs(a[1]-b[1])<=t && Math.abs(a[2]-b[2])<=t && Math.abs(a[3]-b[3])<=t;
  }
  function deleteMaskDuplicates(clipGrp, mask, tol){
    // Remove any extra paths inside the clipped group that match the mask bounds (common leftover "box path").
    // Keeps the true clipping path.
    tol = (tol==null)?0.5:tol;
    if (!clipGrp || !mask) return 0;
    var mb=null; try{ mb = mask.geometricBounds; }catch(_){ return 0; }
    var deleted=0;
    try{
      for (var i=clipGrp.pathItems.length-1; i>=0; i--){
        var p = clipGrp.pathItems[i];
        if (!p) continue;
        if (p === mask) continue;
        try{ if (p.clipping) continue; }catch(_){}
        var b=null; try{ b=p.geometricBounds; }catch(_){ b=null; }
        if (!b) continue;
        if (_boundsNear(b, mb, tol)){
          try{ p.remove(); deleted++; }catch(_){}
        }
      }
    }catch(_){}
    return deleted;
  }

function ensureRect(i, L,T,R,B, col, opac){
    var w = R - L, h = T - B, it = rectRefs[i];
    if (!it || it.typename !== "PathItem"){ it = overlay.pathItems.rectangle(T, L, w, h); rectRefs[i] = it; }
    else { it.left = L; it.top = T; it.width = w; it.height = h; }
    it.stroked = false; it.filled = true; it.fillColor = col; it.opacity = 45; it.overprintFill = false;
    var lbl = labelRefs[i]; if (!lbl || lbl.typename !== "TextFrame"){ lbl = overlay.textFrames.add(); labelRefs[i] = lbl; }
    lbl.contents = "P" + (i+1); lbl.left = L + IN(0.15); lbl.top = T - IN(0.25);
    var k = rgb(0,0,0); lbl.textRange.characterAttributes.fillColor = k; lbl.textRange.characterAttributes.size = 12;
  }
  function trimOverlays(n){
    for (var i=n;i<rectRefs.length;i++){ try{ rectRefs[i].remove(); }catch(_){ } }
    for (var j=n;j<labelRefs.length;j++){ try{ labelRefs[j].remove(); }catch(_){ } }
    rectRefs.length=n; labelRefs.length=n;
  }
  function spreadPanels(gap, vertical){
    var edge = vertical ? 0 : 1;
    var opposite = vertical ? 2 : 3;
    var direction = vertical ? 1 : -1;
    // Leave P1 at the master contour's leading edge and place later panels by their masks.
    var position = ctx.orig[0][edge];
    for (var i = 0; i < ctx.clips.length; i++){
      var bounds = ctx.orig[i];
      var shift = position - bounds[edge];
      if (shift) ctx.clips[i].translate(vertical ? shift : 0, vertical ? 0 : shift);
      position += bounds[opposite] - bounds[edge] + direction * gap;
    }
  }

  // --- Dialog UI ---
  var dlg = new Window('dialog','Paneler — Clip Only (Orientable, Live Overlays)');
  dlg.alignChildren='fill'; dlg.margins=10; dlg.spacing=8;

  var pTop = dlg.add('panel', undefined, 'Layout'); pTop.margins=8; pTop.spacing=6; pTop.orientation='column';
  var gSel = pTop.add('group'); var cbSel = gSel.add('checkbox', undefined, 'Use selection only'); cbSel.value = true; cbSel.enabled = false;
  var gOrient = pTop.add('group'); gOrient.add('statictext', undefined, 'Orientation:'); var ddOrient = gOrient.add('dropdownlist', undefined, ['Vertical (L→R)','Horizontal (T→B)']); ddOrient.selection=0;
  var gN = pTop.add('group'); gN.add('statictext', undefined, '# Panels:'); var eN = gN.add('edittext', undefined, String(DEFAULT_N)); eN.characters=4;
  var gOv = pTop.add('group'); gOv.add('statictext', undefined, 'Overlap (in):'); var eOv = gOv.add('edittext', undefined, String(DEFAULT_OVL)); eOv.characters=6;
  var cbNoOverlap = gOv.add('checkbox', undefined, 'No overlap'); cbNoOverlap.value = false;
  var gGap = pTop.add('group'); gGap.add('statictext', undefined, 'Preview gap (visual only, in):'); var eGap = gGap.add('edittext', undefined, String(DEFAULT_GAP)); eGap.characters=6;

  var gMan = pTop.add('group'); var cbManual = gMan.add('checkbox', undefined, 'Manual PRINTABLE span (sum of panels, in):');
  var eManual = gMan.add('edittext', undefined, ''); eManual.characters=8; cbManual.value=false; eManual.enabled=false;
  cbManual.onClick=function(){ eManual.enabled=cbManual.value; livePreview(); };

  var gAuto = pTop.add('group'); var cbAuto = gAuto.add('checkbox', undefined, 'Auto-fit last panel to target/edge'); cbAuto.value=true;

  var stats = dlg.add('panel', undefined, 'Math (live)'); stats.margins=8; stats.spacing=6; stats.alignChildren='left';
  var tSpan   = stats.add('statictext', undefined, 'Cut span: — in');
  var tTarget = stats.add('statictext', undefined, 'Target printable: — in');
  var tUsed   = stats.add('statictext', undefined, 'Sum of steps: — in');
  var tRemain = stats.add('statictext', undefined, 'Remaining to target: — in');

  var stepsPanel = dlg.add('panel', undefined, 'Panel Steps (PRINTABLE widths in inches)'); stepsPanel.margins=8; stepsPanel.spacing=6; stepsPanel.alignChildren='fill';
  var list = stepsPanel.add('group'); list.orientation='column'; list.alignChildren='fill';
  var gBtns = stepsPanel.add('group'); gBtns.alignment='right'; var bEq=gBtns.add('button',undefined,'Equalize'); var bAdd=gBtns.add('button',undefined,'Add'); var bRem=gBtns.add('button',undefined,'Remove Last');

  var run = dlg.add('group'); run.alignment='right'; var bGen = run.add('button',undefined,'Generate'); var bClose = run.add('button',undefined,'Close');

  function parseF(s){ var m = String(s||'').match(/-?\d*\.?\d+/); return m ? parseFloat(m[0])||0 : 0; }

  var stepFields=[], steps=[];
  function compute(){
    var N = Math.max(1, Math.round(parseF(eN.text) || DEFAULT_N));
    var ovEntered = parseF(eOv.text);
    var ov = cbNoOverlap.value ? 0 : Math.max(0, isFinite(ovEntered) ? ovEntered : DEFAULT_OVL);
    var b = cutBounds;
    var spanIn = (ddOrient.selection.index===0) ? TOIN(b[2]-b[0]) : TOIN(b[1]-b[3]); // width or height
    // Panel step values are advances across the artwork. Overlap changes clip size/position,
    // not the total advance required to cover the cut span.
    var target = cbManual.value ? Math.max(0, parseF(eManual.text)||0) : spanIn;
    return {N:N, ov:ov, spanIn:spanIn, target:target, L:b[0], T:b[1], R:b[2], B:b[3]};
  }
  function refreshStats(){
    var S = compute(); var sum=0; for (var i=0;i<steps.length;i++) sum+=steps[i];
    tSpan.text   = 'Cut span: '   + f3(S.spanIn) + ' in';
    tTarget.text = 'Target printable: ' + f3(S.target) + ' in';
    tUsed.text   = 'Sum of steps: '     + f3(sum)      + ' in';
    tRemain.text = 'Remaining to target: ' + f3(S.target - sum) + ' in';
  }
  function rebuild(){
    for (var i=list.children.length-1;i>=0;i--) list.remove(list.children[i]);
    stepFields.length=0;
    for (var k=0;k<steps.length;k++){
      var row=list.add('group'); row.spacing=8; row.add('statictext',undefined,'P'+(k+1)+':');
      var ed=row.add('edittext',undefined,f3(steps[k])); ed.characters=7; stepFields.push(ed);
      (function(idx,edr){
        edr.onChanging=function(){ var v=parseF(edr.text); if (!isFinite(v) || v < MIN_STEP) v = MIN_STEP; steps[idx]=v; livePreview(); };
        edr.onChange=edr.onChanging;
      })(k,ed);
    }
    dlg.layout.layout(true);
    livePreview();
  }
  function equalize(){
    var S=compute(); var each=S.target/S.N; steps=[]; for (var i=0;i<S.N;i++) steps.push(each); rebuild();
  }
  bEq.onClick=equalize;
  bAdd.onClick=function(){ steps.push( steps.length ? steps[steps.length-1] : 10 ); eN.text=String(steps.length); rebuild(); };
  bRem.onClick=function(){ if (steps.length>1){ steps.pop(); eN.text=String(steps.length); rebuild(); } };

  eN.onChanging=function(){ var N=Math.max(1,Math.round(parseF(eN.text)||DEFAULT_N)); if (N!==steps.length){ equalize(); } else { livePreview(); } };
  eOv.onChanging=function(){ if (!cbManual.value) equalize(); else livePreview(); };
  cbNoOverlap.onClick=function(){
    eOv.enabled = !cbNoOverlap.value;
    if (!cbManual.value) equalize(); else livePreview();
  };
  eManual.onChanging=function(){ if (cbManual.value) livePreview(); };
  cbSel.onClick=function(){ equalize(); };
  cbAuto.onClick=function(){ livePreview(); };
  ddOrient.onChange=function(){ equalize(); };

  equalize();

  // compute last panel printable to hit target when Auto is ON
  function computeLastPrintableUsed(S){
    // Steps are logical advances across the target span. The last step is simply
    // whatever remains after the earlier advances, regardless of overlap mode.
    var usedBeforeLast = 0;
    for (var i=0; i<steps.length-1; i++) usedBeforeLast += steps[i];
    return clamp(S.target - usedBeforeLast, MIN_STEP, 1e9);
  }
  function setLastField(v){
    steps[steps.length-1]=v;
    if (stepFields.length){ var ed=stepFields[steps.length-1]; ed.text=f3(v); }
  }

  function panelWindows(S, vertical){
    var windows = [];
    var advance = 0;
    var overlap = IN(S.ov);
    var span = vertical ? S.R - S.L : S.T - S.B;
    for (var i = 0; i < steps.length; i++){
      // Overlap can only reuse artwork between the master edge and this seam.
      var start = Math.max(0, advance - overlap);
      advance += IN(steps[i]);
      var end = i === steps.length - 1 ? span : advance;
      windows.push(vertical ?
        [S.L + start, S.T, S.L + end, S.B] :
        [S.L, S.T - start, S.R, S.T - end]);
    }
    return windows;
  }

  function livePreview(){
    try{ app.redraw(); }catch(_){ }
    var S = compute();
    if (steps.length < 1) return;
    if (cbAuto.value) setLastField(computeLastPrintableUsed(S));
    var windows = panelWindows(S, ddOrient.selection.index===0);
    for (var i = 0; i < windows.length; i++){
      var bounds = windows[i];
      var color = pal[i % pal.length];
      ensureRect(i, bounds[0], bounds[1], bounds[2], bounds[3], rgb(color[0],color[1],color[2]), 42);
    }
    trimOverlays(windows.length);
    refreshStats();
    try{ app.redraw(); }catch(_){ }
  }

  // ---- Build helpers ----
  // ---- Clip cleanup (remove any existing clipping masks inside duplicated artwork) ----
  function _isClipItem(it){
    if (!it) return false;
    try{
      if (it.typename === "PathItem") return !!it.clipping;
      if (it.typename === "CompoundPathItem"){
        for (var i=0;i<it.pathItems.length;i++){ if (it.pathItems[i].clipping) return true; }
      }
    }catch(_){}
    return false;
  }

  function _releaseClippedGroup(g){
    if (!g || g.typename !== "GroupItem" || !g.clipped) return;
    var parent = g.parent;
    // Snapshot children in stacking order
    var kids = [];
    try{
      for (var i=0;i<g.pageItems.length;i++) kids.push(g.pageItems[i]);
    }catch(_){}
    // Move non-clip items out
    for (var k=0;k<kids.length;k++){
      var it = kids[k];
      if (!it) continue;
      if (_isClipItem(it)) continue;
      try{ it.move(parent, ElementPlacement.PLACEATEND); }catch(_){}
    }
    // Remove clipping shapes remaining in group
    try{
      for (var p=g.pageItems.length-1; p>=0; p--){
        var it2 = g.pageItems[p];
        if (_isClipItem(it2)){
          try{
            // Ensure paths aren't left flagged
            if (it2.typename === "PathItem") it2.clipping = false;
            if (it2.typename === "CompoundPathItem"){
              for (var j=0;j<it2.pathItems.length;j++){ try{ it2.pathItems[j].clipping=false; }catch(_){ } }
            }
          }catch(_){}
          try{ it2.remove(); }catch(_){}
        }
      }
    }catch(_){}
    // Finally remove the (now empty) group
    try{ g.remove(); }catch(_){}
  }

  function stripExistingClips(container){
    if (!container) return;
    // recurse into nested groups first
    try{
      for (var i=container.groupItems.length-1; i>=0; i--){
        var g = container.groupItems[i];
        stripExistingClips(g);
        if (g && g.typename === "GroupItem" && g.clipped) _releaseClippedGroup(g);
      }
    }catch(_){}
  }

  function collectSrcItems(S){
    var arr=[];
    function pushIf(it){
      try{ var lay = it.layer; if (lay && lay.name === "__PANEL_PREVIEW__") return; }catch(_){ }
      if (!it.locked && !it.hidden) arr.push(it);
    }
    if (cbSel.value && ctx.source.length){
      for (var i=0;i<ctx.source.length;i++) {
        if(ctx.source[i]!==ctx.master)pushIf(ctx.source[i]);
      }
    } else {
      for (var j=0;j<doc.pageItems.length;j++) pushIf(doc.pageItems[j]);
    }
    return arr;
  }

  function removeMasterCopy(group){
    for(var i=group.pageItems.length-1;i>=0;i--){
      var item=group.pageItems[i];
      if(item.parent!==group)continue;
      if(item.name===ctx.masterMarker &&
          (item.typename==="PathItem" || item.typename==="CompoundPathItem")){
        item.remove();
      }else if(item.typename==="GroupItem"){
        removeMasterCopy(item);
      }
    }
  }

  bGen.onClick = function(){
    var S = compute();
    var gap = IN(parseF(eGap.text)||DEFAULT_GAP);
    var src = collectSrcItems(S);
    ctx.vertical = ddOrient.selection.index===0;
    var windows = panelWindows(S, ctx.vertical);

    // Remove preview layer so it doesn't get duplicated.
    try{ overlay.remove(); }catch(_){}

    for (var i = 0; i < windows.length; i++){
      var bounds = windows[i];
      var layer = doc.layers.add();
      layer.name = "Panel_" + ("0"+(i+1)).slice(-2);
      var clipGrp = layer.groupItems.add();
      clipGrp.name = layer.name + "_CLIPPED";

      for (var k = 0; k < src.length; k++){
        try{ src[k].duplicate(clipGrp, ElementPlacement.PLACEATEND); }catch(_){}
      }
      removeMasterCopy(clipGrp);
      stripExistingClips(clipGrp);

      var mask = clipGrp.pathItems.rectangle(bounds[1], bounds[0], bounds[2]-bounds[0], bounds[1]-bounds[3]);
      mask.stroked=false; mask.filled=true; mask.clipping=true; clipGrp.clipped=true;
      if (ctx.vertical) deleteMaskDuplicates(clipGrp, mask, 0.5);
      else addOutlineFromMask(mask, clipGrp, 1);

      ctx.panels.push(layer);
      ctx.clips.push(clipGrp);
      ctx.orig.push(mask.geometricBounds.slice(0));
    }
    spreadPanels(gap, ctx.vertical);
    ctx.panelOK = true; dlg.close(1); alert("Panel generation complete.");
  };

  // wire close and preview
  bClose.onClick = function(){ dlg.close(0); };
  dlg.onShow = function(){ livePreview(); try{ app.redraw(); }catch(_){ } };
  dlg.layout.layout(true);
  dlg.center();
  dlg.show(); try { overlay.remove(); } catch (_) {}

}
function runCuts(){

  if (app.documents.length === 0) { alert("Open a document first."); return; }
  var doc = app.activeDocument;

  // ---------------- SETTINGS ----------------
  var PANEL_NAME_RE = /^panel[\s_\-]*\d+$/i;

  var OUT_LAYER_NAME = ctx.cutName;
  var TEMP_LAYER_NAME = ctx.tempName;


  // Keep ONE master cut for future ops (moved/duplicated into this layer and sent to bottom)
  var MASTER_LAYER_NAME = "__MASTER_CUT__";
  var CUT_SPOT_NAME = "CutContour";
  var CUT_STROKE_PT = 1;

  var DELETE_MASTER_SOURCE = false;  // delete master after generation (default for production)
  var KEEP_ONE_MASTER_CUT = true; // if true, preserves exactly one master cut in MASTER_LAYER_NAME (and still deletes other stray masters)
  // ------------------------------------------

  function getOrMakeLayer(name){
    var l;
    try { l = doc.layers.getByName(name); }
    catch(e){ l = doc.layers.add(); l.name = name; }
    l.locked = false; l.visible = true;
    return l;
  }


  function getOrMakeLayerAtBottom(name){
    var l = getOrMakeLayer(name);
    // send to bottom of top-level layers stack
    try { l.zOrder(ZOrderMethod.SENDTOBACK); } catch(_){}
    return l;
  }

  function preserveOneMasterCut(masterItem){
    // Move the detected master into MASTER_LAYER_NAME (bottom). If it can't be moved, duplicate it there.
    if (!masterItem) return null;
    var masterLayer = getOrMakeLayerAtBottom(MASTER_LAYER_NAME);
    var kept = null;
    try{
      unlockChain(masterItem);
      masterItem.move(masterLayer, ElementPlacement.PLACEATEND);
      kept = masterItem;
    }catch(_){
      try{
        kept = masterItem.duplicate(masterLayer, ElementPlacement.PLACEATEND);
      }catch(__){
        kept = null;
      }
    }
    return kept;
  }


  function findPanelLayers(){
    var arr = [];
    function walk(layerCollection){
      for (var i=0; i<layerCollection.length; i++){
        var lyr = layerCollection[i];
        if (!lyr) continue;
        try { if (PANEL_NAME_RE.test(lyr.name)) arr.push(lyr); } catch(_){}
        try { if (lyr.layers && lyr.layers.length) walk(lyr.layers); } catch(_){}
      }
    }
    walk(doc.layers);

    arr.sort(function(a,b){
      function num(nm){ var m=(nm||"").match(/(\d+)\s*$/); return m?parseInt(m[1],10):0; }
      return num(a.name) - num(b.name);
    });
    return arr;
  }

  function areaFromBounds(b){ return Math.abs((b[2]-b[0]) * (b[1]-b[3])); }

  function getItemBounds(it){
    try { return it.geometricBounds; } catch(_){}
    try { return it.visibleBounds; } catch(_){}
    return null;
  }

  function findPanelClipPath(panelLayer){
    function consider(p, best){
      if (!p) return best;
      try { if (!p.clipping || !p.closed) return best; } catch(_){ return best; }
      var a = 0; try { a = areaFromBounds(p.geometricBounds); } catch(_){ a = 0; }
      if (a > best.area){ best.area = a; best.path = p; }
      return best;
    }
    var best = { path:null, area:0 };
    try{
      for (var i=0;i<panelLayer.groupItems.length;i++){
        var g = panelLayer.groupItems[i];
        if (g && g.clipped){
          for (var j=0;j<g.pathItems.length;j++) best = consider(g.pathItems[j], best);
          for (var k=0;k<g.compoundPathItems.length;k++){
            var cp = g.compoundPathItems[k];
            try{ for (var m=0;m<cp.pathItems.length;m++) best = consider(cp.pathItems[m], best); }catch(_){}
          }
        }
      }
    }catch(_){}
    return best.path;
  }

  function makeRectFromBounds(b, layer){
    var left = b[0], top = b[1], right = b[2], bottom = b[3];
    var w = right - left;
    var h = top - bottom;
    var r = layer.pathItems.rectangle(top, left, w, h);
    return r;
  }

  function getCutStrokeColor(){
    var spot;
    try{
      spot=doc.spots.getByName(CUT_SPOT_NAME);
    }catch(_){
      var color;
      if(doc.documentColorSpace===DocumentColorSpace.CMYK){
        color=new CMYKColor();
        color.cyan=0; color.magenta=100; color.yellow=0; color.black=0;
      }else{
        color=new RGBColor();
        color.red=255; color.green=0; color.blue=255;
      }
      spot=doc.spots.add();
      spot.name=CUT_SPOT_NAME;
      spot.colorType=ColorModel.SPOT;
      spot.color=color;
    }
    var stroke=new SpotColor();
    stroke.spot=spot;
    stroke.tint=100;
    return stroke;
  }

  function unlockChain(it){
    try { it.locked = false; } catch(_){}
    try { it.hidden = false; } catch(_){}
    var p = null;
    try { p = it.parent; } catch(_){ p = null; }
    var guard = 0;
    while (p && guard++ < 40){
      try { if (p.typename === "Layer"){ p.locked = false; p.visible = true; } } catch(_){}
      try { if (p.typename === "GroupItem"){ p.locked = false; p.hidden = false; } } catch(_){}
      try { p = p.parent; } catch(_){ p = null; }
    }
  }

  function tryMenu(cmd){ try { app.executeMenuCommand(cmd); return true; } catch(e){ return false; } }

  function normalizeAsCutStroke(it, strokeColor){
    try{
      if (it.typename === "GroupItem") { for(var j=0;j<it.pageItems.length;j++) if(it.pageItems[j].parent===it) normalizeAsCutStroke(it.pageItems[j],strokeColor); } else if (it.typename === "PathItem"){
        it.filled = false;
        it.stroked = true;
        it.strokeWidth = CUT_STROKE_PT;
        it.strokeColor = strokeColor;
      } else if (it.typename === "CompoundPathItem"){
        for (var i=0;i<it.pathItems.length;i++){
          var p = it.pathItems[i];
          if (!p) continue;
          p.filled = false;
          p.stroked = true;
          p.strokeWidth = CUT_STROKE_PT;
          p.strokeColor = strokeColor;
        }
      }
    }catch(_){}
  }

  function collectPaths(container, arr){
    var items = null;
    try { items = container.pageItems; } catch(_){ items = null; }
    if (!items) return;
    for (var i=0;i<items.length;i++){
      var it = items[i];
      if (!it) continue;
      var t = "";
      try { t = it.typename; } catch(_){ continue; }
      if (t === "GroupItem") collectPaths(it, arr);
      else if (t === "PathItem" || t === "CompoundPathItem") arr.push(it);
    }
  }

  function doIntersectGetResults(group){
    // Runs Live Pathfinder Intersect on the given group and returns the resulting pageItems (selection).
    // Much more reliable than scanning tempLayer bounds.
    app.selection = null;
    try { group.selected = true; } catch(_){}

    if (!tryMenu("Live Pathfinder Intersect")) return [];

    // Expand result
    tryMenu("expandStyle");

    // Ungroup a couple times so we get real PathItems/CompoundPathItems
    tryMenu("ungroup");
    tryMenu("ungroup");

    var sel = [];
    try{
      if (doc.selection && doc.selection.length){
        for (var i=0;i<doc.selection.length;i++) sel.push(doc.selection[i]);
      }
    }catch(_){}

    return sel;
  }


  
  // -------- RUN --------
  var panels = ctx.panels;
  if (!panels.length){ alert("No Panel_* layers found (e.g., Panel_01, Panel1)."); return; }

  var master = ctx.master;
  if (!master){ alert("Couldn't find a master cut object. Ensure it uses Spot 'CutContour' or is visible/unlocked."); return; }


  // Optionally preserve exactly one master cut at bottom
  var keptMaster = null;
  if (DELETE_MASTER_SOURCE && KEEP_ONE_MASTER_CUT){
    keptMaster = preserveOneMasterCut(master);
    if (keptMaster) master = keptMaster;
  }
  var outLayer = getOrMakeLayer(OUT_LAYER_NAME);
  var tempLayer = getOrMakeLayer(TEMP_LAYER_NAME);
  tempLayer.zOrder(ZOrderMethod.BRINGTOFRONT);

  var strokeColor = getCutStrokeColor();

  var made = 0;
  var failed = 0;

  for (var i=0;i<panels.length;i++){
    var pl = panels[i];
    var clip = null;
    var cg = ctx.clips[i];
    for (var ci=0; ci<cg.pathItems.length; ci++) { if(cg.pathItems[ci].clipping && cg.pathItems[ci].parent === cg) {clip=cg.pathItems[ci];break;} }
    var pb = null;

    if (clip){
      try { pb = clip.geometricBounds; } catch(_){ pb = null; }
    }
    // Do not substitute artwork bounds for an absent panel mask.
    if (!pb){ failed++; continue; }

    var windowBounds = pb.slice(0);
    if (i === 0) {
      // Leave clearance where Pathfinder's window meets the master at P1's outer edge.
      // The original clip bounds still control alignment and print bleed.
      if (ctx.vertical) windowBounds[0] -= 0.01;
      else windowBounds[1] += 0.01;
    }
    var rect = makeRectFromBounds(windowBounds, tempLayer);
    unlockChain(rect);
    rect.stroked = false;
    rect.filled = true;

// duplicate master
    var cutDup = null;
    try { cutDup = master.duplicate(tempLayer, ElementPlacement.PLACEATEND); }
    catch(_){ try { rect.remove(); } catch(__){} failed++; continue; }
    unlockChain(cutDup);
    // Keep master aligned with actual panel movement (zero if original spread was a no-op).
    var ob=ctx.orig[i]; cutDup.translate(pb[0]-ob[0],pb[1]-ob[1]);

    // Intersect the enclosed contour region using the path itself as its boundary.
    // Outlining the stroke would create a thin ring with two cut edges.
    var filledCut = cutDup;
    var paths = contourPaths(filledCut);
    for (var q = 0; q < paths.length; q++) {
      paths[q].filled = true;
      paths[q].fillColor = strokeColor;
      paths[q].stroked = false;
    }

    // group them so pathfinder plays nice
    var g = tempLayer.groupItems.add();
    try { rect.move(g, ElementPlacement.PLACEATEND); } catch(_){}
    try { filledCut.move(g, ElementPlacement.PLACEATEND); } catch(_){}

    var results = doIntersectGetResults(g);

    if (!results || results.length === 0){
      try { g.remove(); } catch(_){}
      failed++;
      continue;
    }

    // remove filled Pathfinder debris before collecting/moving results
    // Move Pathfinder results to OUT and normalize as cut stroke
    var movedThisPanel = 0; ctx.cuts[i] = [];
    for (var rri=0; rri<results.length; rri++){
      var it = results[rri];
      if (!it) continue;
      try{
        if (it === master) continue;
      }catch(_){}
      try{
        it.move(outLayer, ElementPlacement.PLACEATEND);
        normalizeAsCutStroke(it, strokeColor);
        ctx.cuts[i].push(it);
        movedThisPanel++;
      }catch(_){}
    }

    // wipe temp layer contents so next panel starts clean
    try{
      for (var zz=tempLayer.pageItems.length-1; zz>=0; zz--){
        try { tempLayer.pageItems[zz].remove(); } catch(_){}
      }
    }catch(_){}
if (movedThisPanel === 0) failed++;
    else made += movedThisPanel;
  }

  // cleanup temp
  try{
    for (var k=tempLayer.pageItems.length-1; k>=0; k--){
      try { tempLayer.pageItems[k].remove(); } catch(_){}
    }
    if (tempLayer.pageItems.length === 0 && tempLayer.layers.length === 0) tempLayer.remove();
  }catch(_){}

ctx.cutOK = (failed === 0 && made > 0);
alert("Generated paneled cut strokes via clip+Intersect\n\n" +
        "Panels found: " + panels.length + "\n" +
        "Cut pieces moved to " + OUT_LAYER_NAME + ": " + made + "\n" +
        "Panels failed: " + failed + "\n\n" +
        "Master deleted: " + (DELETE_MASTER_SOURCE ? "YES" : "no"));

}
function runBundle(){

  if (app.documents.length === 0) { alert("Open a document first."); return; }
  var doc = app.activeDocument;

  // ---------- SETTINGS ----------
  var CUT_LAYER_NAME = ctx.cutName;
  var OUT_LAYER_NAME = ctx.bundleName;

  // Leftover cuts (usually big master cut) handling:
  // "move" -> move to __CUT_MASTER__ ; "delete" -> delete them ; "keep" -> leave in __CUT__
  var LEFTOVER_CUTS_ACTION = "keep"; // nuke master leftovers by default
  var CUT_MASTER_LAYER_NAME = "__CUT_MASTER__";

  // Delete original panel layers after bundling if they end up empty
  var DELETE_EMPTY_PANEL_LAYERS = true;

  // If true, attempts Pathfinder Merge on cuts within each panel group (optional, can be flaky)
  var MERGE_CUTS_PER_PANEL = false;
  // ----------------------------

  var PANEL_NAME_RE = /^panel[\s_\-]*\d+$/i;

  function getOrMakeLayer(name){
    var l;
    try { l = doc.layers.getByName(name); }
    catch(e){ l = doc.layers.add(); l.name = name; }
    l.locked = false; l.visible = true;
    return l;
  }

  function allLayersRecursive(parent){
    var res = [];
    function walk(layerCollection){
      for (var i=0; i<layerCollection.length; i++){
        var lyr = layerCollection[i];
        res.push(lyr);
        try { if (lyr.layers && lyr.layers.length) walk(lyr.layers); } catch(_){}
      }
    }
    walk(parent.layers);
    return res;
  }

  function findPanelLayers(){
    var all = allLayersRecursive(doc);
    var arr = [];
    for (var i=0; i<all.length; i++){
      var lyr = all[i];
      try { if (PANEL_NAME_RE.test(lyr.name)) arr.push(lyr); } catch(_){}
    }
    arr.sort(function(a,b){
      function num(nm){
        var m = (nm||"").match(/(\d+)\s*$/);
        return m ? parseInt(m[1],10) : 0;
      }
      return num(a.name) - num(b.name);
    });
    return arr;
  }

  function areaFromBounds(b){ return Math.abs((b[2]-b[0]) * (b[1]-b[3])); }

  function findPanelClipBox(panelLayer){
    function considerPath(p, best){
      if (!p) return best;
      try { if (!p.clipping) return best; } catch(_){ return best; }
      try { if (!p.closed) return best; } catch(_){ return best; }
      var a = 0; try { a = areaFromBounds(p.geometricBounds); } catch(_) { a = 0; }
      if (a > best.area){ best.area = a; best.path = p; }
      return best;
    }
    var best = { path:null, area:0 };
    try{
      for (var i=0;i<panelLayer.groupItems.length;i++){
        var g = panelLayer.groupItems[i];
        if (g && g.clipped){
          for (var j=0;j<g.pathItems.length;j++) best = considerPath(g.pathItems[j], best);
          for (var k=0;k<g.compoundPathItems.length;k++){
            var cp = g.compoundPathItems[k];
            try{ for (var m=0;m<cp.pathItems.length;m++) best = considerPath(cp.pathItems[m], best); }catch(_){}
          }
        }
      }
    }catch(_){}
    return best.path;
  }

  function centerOfBounds(b){ return [(b[0]+b[2])/2, (b[1]+b[3])/2]; }

  function pointInBounds(pt, b){
    var x = pt[0], y = pt[1];
    return (x >= b[0] && x <= b[2] && y <= b[1] && y >= b[3]);
  }


  function getItemBounds(it){
    // Prefer geometricBounds so stroke width doesn't blow up visibleBounds.
    // Fallback to visibleBounds if geometricBounds fails.
    try { return it.geometricBounds; } catch(_){}
    try { return it.visibleBounds; } catch(_){}
    return null;
  }

  function boundsContained(inner, outer, tol){
    // inner/outer are [L, T, R, B] in AI coords
    tol = (tol === undefined) ? 0 : tol;
    return (inner[0] >= outer[0] - tol &&
            inner[2] <= outer[2] + tol &&
            inner[1] <= outer[1] + tol &&
            inner[3] >= outer[3] - tol);
  }

  function overlapsBounds(a, b){
    // returns true if rectangles overlap at all
    return !(a[2] < b[0] || a[0] > b[2] || a[3] > b[1] || a[1] < b[3]);
  }

  function countOverlappingPanels(cutB, panelBounds){
    var n = 0;
    for (var i=0;i<panelBounds.length;i++){
      if (overlapsBounds(cutB, panelBounds[i].bounds)) n++;
    }
    return n;
  }
  function tryMenu(cmd){ try { app.executeMenuCommand(cmd); return true; } catch(e){ return false; } }

  function mergeSelection(){
    if (!tryMenu("Live Pathfinder Merge")) return false;
    tryMenu("expandStyle");
    tryMenu("ungroup");
    return true;
  }

  function isLayerEmptyRecursive(lyr){
    try {
      if (lyr.pageItems.length > 0) return false;
      for (var i=0; i<lyr.layers.length; i++){
        if (!isLayerEmptyRecursive(lyr.layers[i])) return false;
      }
      return true;
    } catch(_){}
    return false;
  }

  function deleteEmptyLayersRecursive(lyr){
    for (var i=lyr.layers.length-1; i>=0; i--){
      var sub = lyr.layers[i];
      deleteEmptyLayersRecursive(sub);
      try { if (isLayerEmptyRecursive(sub)) sub.remove(); } catch(_){}
    }
  }

  function uniquePush(arr, item){
    for (var i=0;i<arr.length;i++){ if (arr[i] === item) return; }
    arr.push(item);
  }

  function topLevelAncestor(it){
    // climb until direct child of a Layer
    var cur = it;
    var guard = 0;
    while (cur && guard++ < 50){
      try{
        if (cur.parent && cur.parent.typename === "Layer") return cur;
        cur = cur.parent;
      }catch(_){ return it; }
    }
    return it;
  }

  function collectTopLevelItemsInLayer(lyr){
    // returns unique top-level items (parent is that layer)
    var res = [];
    var items = null;
    try { items = lyr.pageItems; } catch(_){ items = null; }
    if (!items) return res;

    for (var i=0; i<items.length; i++){
      var it = items[i];
      if (!it) continue;
      try { var tl = topLevelAncestor(it); } catch(_){ continue; }
      try { if (tl && tl.parent === lyr) uniquePush(res, tl); } catch(_){}
    }
    return res;
  }

  function collectTopLevelItemsRecursive(layerRoot){
    // collect top-level items for layerRoot and all its sublayers
    var all = [];
    function walk(lyr){
      var tops = collectTopLevelItemsInLayer(lyr);
      for (var t=0; t<tops.length; t++) uniquePush(all, tops[t]);
      try{
        for (var i=0; i<lyr.layers.length; i++) walk(lyr.layers[i]);
      }catch(_){}
    }
    walk(layerRoot);
    return all;
  }

  function collectTopLevelCuts(cutLayer){
    // cuts are expected to be top-level in __CUT__, but we support grouped/nested anyway
    var res = [];
    var items = null;
    try { items = cutLayer.pageItems; } catch(_){ items = null; }
    if (!items) return res;

    for (var i=0; i<items.length; i++){
      var it = items[i];
      if (!it) continue;
      var tl = null;
      try { tl = topLevelAncestor(it); } catch(_){ tl = it; }
      try { if (tl && tl.parent === cutLayer) uniquePush(res, tl); } catch(_){}
    }
    return res;
  }

  // ---------- RUN ----------
  var cutLayer;
  try { cutLayer = doc.layers.getByName(CUT_LAYER_NAME); }
  catch(e){ alert('No "' + CUT_LAYER_NAME + '" layer found. Run the extractor first.'); return; }

  var panels = ctx.panels;
  if (!panels.length){ alert("No panel layers found (names like Panel_01 / Panel1)."); return; }

  var panelBounds = [];
  for(var p=0;p<panels.length;p++) panelBounds.push({layer:panels[p]});
  var outLayer = getOrMakeLayer(OUT_LAYER_NAME);
  outLayer.zOrder(ZOrderMethod.BRINGTOFRONT);
  var leftovers=[];
  var bundledPanels = 0;
  var bundledCuts = 0;

  for (var i=0; i<panelBounds.length; i++){
    var panelLayer = panelBounds[i].layer;
    var b = panelBounds[i].bounds;

    var g = outLayer.groupItems.add();
    try { g.name = panelLayer.name + "_BUNDLE"; } catch(_){}

    // Move TOP-LEVEL art items from panel layer + sublayers into bundle
    var tops = collectTopLevelItemsRecursive(panelLayer);

    // Move from end to preserve stacking as much as possible
    for (var t=tops.length-1; t>=0; t--){
      var art = tops[t];
      if (!art) continue;
      art.move(g, ElementPlacement.PLACEATEND);
    }

    // Each cut is assigned to its generating panel, never by nearby bounds.
    var movedThisPanel = 0;
    var pieces=ctx.cuts[i];
    for(var k=pieces.length-1;k>=0;k--){
      pieces[k].move(g,ElementPlacement.PLACEATBEGINNING);
      movedThisPanel++; bundledCuts++;
    }
    ctx.bundles.push(g);
    if (MERGE_CUTS_PER_PANEL && movedThisPanel > 1){
      app.selection = null;
      try{
        for (var gi=0; gi<g.pageItems.length; gi++){
          var item = g.pageItems[gi];
          if (!item) continue;
          try{
            if (item.typename === "PathItem" && item.stroked && !item.filled) item.selected = true;
            else if (item.typename === "CompoundPathItem") item.selected = true;
          }catch(_){}
        }
      }catch(_){}
      mergeSelection();
      app.selection = null;
    }

    bundledPanels++;
  }

  // Delete empty panel layers
  if (DELETE_EMPTY_PANEL_LAYERS){
    for (var pl=0; pl<panels.length; pl++){
      try { deleteEmptyLayersRecursive(panels[pl]); } catch(_){}
      try { if (isLayerEmptyRecursive(panels[pl])) panels[pl].remove(); } catch(_){}
    }
  }

  ctx.bundleOK = (bundledPanels === panels.length && bundledCuts > 0);
  alert("Bundled panels: " + bundledPanels +
        "\nCuts bundled: " + bundledCuts +
        "\nMaster/leftover cuts handled: " + leftovers.length +
        "\n\nBundles are in: " + OUT_LAYER_NAME);

}
function runBleed(){

  if (!app.documents.length) { alert("Open a document first."); return; }
  var doc = app.activeDocument;
  var PT_PER_IN = 72;

  // --- UI ---
  var dlg = new Window("dialog", "Extend Panel Clips + Artboard from Selection");
  dlg.orientation = "column"; dlg.alignChildren = "fill";

  // Bleed section
  var pBleed = dlg.add("panel", undefined, "Bleed Extend (Panel_*_CLIPPED)");
  pBleed.orientation = "column"; pBleed.alignChildren = "left"; pBleed.margins = 10;
  var g1 = pBleed.add("group"); g1.add("statictext", undefined, "Bleed (inches):");
  var bleedEt = g1.add("edittext", undefined, "0.25"); bleedEt.characters = 8;
  var g2 = pBleed.add("group"); g2.add("statictext", undefined, "Drawing scale 1 : X");
  var scaleEt = g2.add("edittext", undefined, "10"); scaleEt.characters = 8;

  // Artboard section
  var pAB = dlg.add("panel", undefined, "Artboard from Selection (optional)");
  pAB.orientation = "column"; pAB.alignChildren = "left"; pAB.margins = 10;
  var g3 = pAB.add("group"); 
  var cbAB = g3.add("checkbox", undefined, "Create new artboard at selection bounds");
  cbAB.value = false;
  var g4 = pAB.add("group"); g4.add("statictext", undefined, "Padding (inches):");
  var padEt = g4.add("edittext", undefined, "0.00"); padEt.characters = 8;
  padEt.enabled = cbAB.value;
  cbAB.onClick = function(){ padEt.enabled = cbAB.value; };

  // Buttons
  var gBtn = dlg.add("group"); gBtn.alignment = "right";
  var runBtn = gBtn.add("button", undefined, "Run", {name:"ok"});
  var cancelBtn = gBtn.add("button", undefined, "Cancel", {name:"cancel"});
  if (dlg.show() !== 1) return;

  var bleedIn = parseFloat(bleedEt.text || "0.25");
  var scaleX  = parseFloat(scaleEt.text || "10");
  if (!(bleedIn > 0) || !(scaleX > 0)) { alert("Enter positive numbers for Bleed and Scale."); return; }
  var offsetPt = (bleedIn / scaleX) * PT_PER_IN;

  // --- helpers ---
  function isPanelClippedGroup(g){
    return g.typename === "GroupItem" && /^Panel_\d+_CLIPPED$/i.test(g.name || "");
  }
  // Illustrator collections can expose the same nested group through the document,
  // its layer, and its parent group. Track object references so each group is visited once.
  var _walkSeen = [];
  function _alreadySeen(obj){
    for (var s=0; s<_walkSeen.length; s++){
      if (_walkSeen[s] === obj) return true;
    }
    _walkSeen.push(obj);
    return false;
  }
  function walk(container, cb){
    if (!container) return;

    // Recurse through sublayers.
    try{
      if (container.layers){
        for (var i=0; i<container.layers.length; i++) walk(container.layers[i], cb);
      }
    }catch(_){}

    // Recurse through groups, but never process the same GroupItem twice.
    try{
      if (container.groupItems){
        for (var j=0; j<container.groupItems.length; j++){
          var gi = container.groupItems[j];
          if (!gi || _alreadySeen(gi)) continue;
          cb(gi);
          walk(gi, cb);
        }
      }
    }catch(_){}
  }
  function findClipObjectInGroup(g){
    // return PathItem or CompoundPathItem whose clipping property/child is true
    for (var i=0;i<g.pageItems.length;i++){
      var it = g.pageItems[i];
      if (it.typename === "PathItem" && it.clipping) return it;
      if (it.typename === "CompoundPathItem"){
        for (var p=0;p<it.pathItems.length;p++) if (it.pathItems[p].clipping) return it;
      }
    }
    for (var k=0;k<g.groupItems.length;k++){
      var inner = findClipObjectInGroup(g.groupItems[k]);
      if (inner) return inner;
    }
    return null;
  }
  function addRectFromBounds(parent, gb){
    // gb: [xMin, yMax, xMax, yMin]
    var x1=gb[0], y1=gb[1], x2=gb[2], y2=gb[3];
    var w = x2-x1, h = y1-y2;
    var rect = parent.pathItems.rectangle(y1, x1, w, h);
    rect.stroked = false; rect.filled = false;
    return rect;
  }
  function unionGB(a, b){
    return [ Math.min(a[0], b[0]), Math.max(a[1], b[1]), Math.max(a[2], b[2]), Math.min(a[3], b[3]) ];
  }
  function selectionBounds(){
    if (!app.selection || !app.selection.length) return null;
    var acc=null;
    for (var i=0;i<app.selection.length;i++){
      try {
        var gb = app.selection[i].geometricBounds;
        if (!acc) acc = gb.slice();
        else acc = unionGB(acc, gb);
      } catch(_){}
    }
    return acc;
  }

  // --- process: extend panel clips ---
  var panelsSeen=0, panelsUpdated=0, panelsSkipped=0;

  function extendOne(node){
    if (!isPanelClippedGroup(node)) return;
    panelsSeen++;

    var clipObj = findClipObjectInGroup(node);
    if (!clipObj){ panelsSkipped++; return; }

    var gb = clipObj.geometricBounds.slice(); // [xMin, yMax, xMax, yMin]
    gb[0] -= offsetPt; // left
    gb[2] += offsetPt; // right
    gb[1] += offsetPt; // top
    gb[3] -= offsetPt; // bottom

    var newRect = addRectFromBounds(node, gb);
    newRect.clipping = true;
    newRect.move(node, ElementPlacement.PLACEATBEGINNING);
    try { clipObj.remove(); } catch(_){}

    panelsUpdated++;
  }
  for(var i=0;i<ctx.clips.length;i++) extendOne(ctx.clips[i]);

  // --- optional: make artboard at selection bounds ---
  var abMade = false, abRect = null;
  if (cbAB.value){
    var selGB = selectionBounds();
    if (!selGB){
      alert("No selection found to make an artboard from. Panels were extended, but no artboard was created.");
    } else {
      var padIn = parseFloat(padEt.text || "0") || 0;
      var padPt = (padIn / scaleX) * PT_PER_IN;
      selGB[0] -= padPt; // left-
      selGB[2] += padPt; // right+
      selGB[1] += padPt; // top+
      selGB[3] -= padPt; // bottom-

      doc.artboards.add(selGB);
      abMade = true; abRect = selGB;
    }
  }

  var msg = "Extend Panel Clips\n" +
            "Scale: 1:" + scaleX + "\n" +
            "Bleed: " + bleedIn + " in (+" + (offsetPt/PT_PER_IN*scaleX).toFixed(3) + " real in)\n\n" +
            "Panels found: " + panelsSeen + "\n" +
            "Updated: " + panelsUpdated + "\n" +
            "Skipped: " + panelsSkipped;
  if (abMade){
    msg += "\n\nNew artboard created at selection bounds" +
           (parseFloat(padEt.text||"0") ? (" + padding " + padEt.text + " in") : "") + ".";
  }
  alert(msg);

}
})();
