// Paneler_ClipOnly_ManualSpan_AutoFitLast_OverlaysTop_ORIENT (CLEAN)
// - Clip-only tiling with live overlays and auto-fit-last (Versa-like)
// - Orientation: Vertical (L→R) or Horizontal (T→B)
// - Manual printable span (optional), Auto-fit last toggle
// - Overlays in a single top layer, live updates
// - Per-panel layers with clipped subgroups, spread with preview gap
//
// Horizontal rules (requested):
//   • Panel 1 includes the extra overlap
//   • The last panel has NO extra overlap added after it
//
// © patched build

(function () {
  if (app.documents.length === 0) { alert("Open a document first."); return; }
function stage(msg){
    try{var f=new File(Folder.desktop.fsName+"/Panelinator-Manual.txt");
    if(f.open("a")){f.writeln(new Date().toString()+"  "+msg);f.close();}}catch(ignore){}
  }
  stage("Reading selection");var doc = app.activeDocument;
  var session=$.global.__panelInspectRun;

  // Completed side containers are excluded even when Illustrator exposes nested items globally.
  function inCompletedSide(obj){
    var guard = 0;
    while (obj && guard++ < 100){
      try {
        if (obj.typename === "Layer" && /^SIDE - /i.test(obj.name)) return true;
        if (obj.typename === "Document") break;
        obj = obj.parent;
      } catch(e){ break; }
    }
    return false;
  }


  // --- units & helpers ---
  var PT = 72, SF = 1; try { if (doc.scaleFactor) SF = doc.scaleFactor; } catch (e) {}
  function IN(v)   { return (v * PT) / SF; }
  function TOIN(u) { return (u * SF) / PT; }
  function f3(x)   { return (Math.round(x * 1000) / 1000).toFixed(3); }
  function clamp(x,a,b){ return Math.max(a, Math.min(b, x)); }

  var DEFAULT_N = 5, DEFAULT_OVL = 0.5, DEFAULT_GAP = 1.0, MIN_STEP = 0.01;

  function union(a, b) { return [Math.min(a[0], b[0]), Math.max(a[1], b[1]), Math.max(a[2], b[2]), Math.min(a[3], b[3])]; }
  // Explicit contour picker: temporary names survive Illustrator duplication.
  var pickerTag = "__PP_CHOSEN_CONTOUR__" + new Date().getTime() + "_";
  var chosen=[], oldNames=[], candidates=[], selectedRoots=[];
  $.global.__panelContourTag = pickerTag;
  function inMasterLayer(item){
    var layer=item.layer;
    while(layer && layer.typename==="Layer"){
      if(/^MASTER - /i.test(layer.name))return false;
      if(/^(?:__MASTER_CUT__|__CUT_MASTER__|MASTER(?:[ _-]|$))/i.test(layer.name))return true;
      layer=layer.parent;
    }
    return false;
  }

  function gather(it){
    if(it.hidden || it.locked) return;
    if(it.typename === "GroupItem"){
      for(var i=0;i<it.pageItems.length;i++) if(it.pageItems[i].parent===it) gather(it.pageItems[i]);
      return;
    }
    var ps=[];
    if(it.typename==="PathItem") ps=[it];
    else if(it.typename==="CompoundPathItem") for(var j=0;j<it.pathItems.length;j++) ps.push(it.pathItems[j]);
    if(!ps.length) return;
    for(var j=0;j<ps.length;j++) if(!ps[j].closed || ps[j].clipping || ps[j].guides) return;
    for(var j=0;j<candidates.length;j++) if(candidates[j].item===it) return;
    candidates.push({item:it,paths:ps,b:it.geometricBounds.slice(0)});
  }
  function findComplexTemplate(item, templateContext, stats, includeLocked){
    if(inMasterLayer(item) || item.hidden || (!includeLocked && item.locked)) return null;
    var local={paths:0, points:0, lines:0};
    var namedTemplate=templateContext || /template|line[ _-]*drawing|wireframe/i.test(item.name || "");
    if(item.typename==="GroupItem" || item.typename==="CompoundPathItem"){
      var children=item.typename==="GroupItem" ? item.pageItems : item.pathItems;
      for(var i=0;i<children.length;i++){
        if(children[i].parent!==item) continue;
        var problem=findComplexTemplate(children[i],namedTemplate,local,includeLocked);
        if(problem) return problem;
      }
    }else if(item.typename==="PathItem" && !item.clipping && !item.guides){
      local.paths=1;
      local.points=item.pathPoints.length;
      local.lines=item.stroked && !item.filled ? 1 : 0;
    }
    stats.paths+=local.paths;
    stats.points+=local.points;
    stats.lines+=local.lines;
    if((namedTemplate && (local.paths>=100 || local.points>=1500)) ||
       (local.lines>=350 && local.lines>=local.paths*0.9)){
      return item.name || "Selected line drawing";
    }
    return null;
  }

  function onTemplateLayer(item){
    var layer=item.layer;
    while(layer && layer.typename==="Layer"){
      if(/template|line[ _-]*drawing|wireframe/i.test(layer.name || "")) return true;
      layer=layer.parent;
    }
    return false;
  }
  function findVisibleComplexTemplate(layers, inheritedTemplate){
    for(var i=0;i<layers.length;i++){
      var layer=layers[i];
      if(!layer.visible || /^__PANEL_PREVIEW__/.test(layer.name))continue;
      var named=inheritedTemplate || /template|line[ _-]*drawing|wireframe/i.test(layer.name);
      var totals={paths:0,points:0,lines:0};
      for(var j=0;j<layer.pageItems.length;j++){
        var item=layer.pageItems[j];
        if(item.parent!==layer)continue;
        var template=findComplexTemplate(item,named,totals,true);
        if(template)return named?layer.name:template;
      }
      if((named && (totals.paths>=100 || totals.points>=1500)) ||
         (totals.lines>=350 && totals.lines>=totals.paths*0.9))return layer.name;
      var nested=findVisibleComplexTemplate(layer.layers,named);
      if(nested)return nested;
    }
    return null;
  }

  var savedSource=session && session.source;
  var selection=savedSource ? [savedSource] : doc.selection;
  if(!selection || !selection.length){alert("Select the artwork and intended cut contour first.");return;}
  var repaneling=!!savedSource;
  for(var si=0;si<selection.length;si++){
    var selected=selection[si];
    if(selected.typename==="GroupItem" && /^Panel_\d+_CLIPPED$/i.test(selected.name) &&
       selected.parent.typename==="GroupItem" && /^Panel_\d+_BUNDLE$/i.test(selected.parent.name)){
      selected=selected.parent;
    }
    if(selectedIndex(selected,selectedRoots))continue;
    selectedRoots.push(selected);
    if(!inMasterLayer(selected) && (inCompletedSide(selected) || /^Panel_\d+_BUNDLE$/i.test(selected.name)))repaneling=true;
  }
  var templateTotals={paths:0,points:0,lines:0};
  var namedLayerTotals={paths:0,points:0,lines:0};
  for(var si=0;si<selectedRoots.length;si++){
    var root=selectedRoots[si], namedLayer=onTemplateLayer(root);
    var template=findComplexTemplate(root,namedLayer,namedLayer?namedLayerTotals:templateTotals);
    if(template){
      alert("Complex vector template: "+template+"\nSelect the template by itself and run Rasterize Template from the launcher, then select the artwork and cut again.");
      return;
    }
  }
  if(namedLayerTotals.paths>=100 || namedLayerTotals.points>=1500 ||
     (templateTotals.lines>=350 && templateTotals.lines>=templateTotals.paths*0.9)){
    alert("Complex vector line drawing in the selection. Select the template by itself and run Rasterize Template from the launcher.");
    return;
  }
  for(var si=0;si<selectedRoots.length;si++) gather(selectedRoots[si]);
  if(!candidates.length){alert("No closed paths or compound paths in selection.");return;}
  var pw=new Window("dialog","Choose CutContour from selection");pw.orientation="column";pw.alignChildren="fill";
  pw.add("statictext",undefined,"Choose the actual cut shape(s). Ctrl-click to select multiple paths.");
  var fr=pw.add("group");fr.add("statictext",undefined,"Stroke color:");var search=fr.add("edittext",undefined,"");search.characters=18;var colors=fr.add("dropdownlist",undefined,["All stroke colors"]);colors.preferredSize.width=230;var allBtn=fr.add("button",undefined,"Select all matches");
  var pr=pw.add("group");pr.alignChildren=["fill","fill"];
  var lb=pr.add("listbox",undefined,[],{multiselect:true});lb.preferredSize=[430,320];
  var allB=null;
  function colorLabel(p){try{if(!p.stroked)return "No stroke";var c=p.strokeColor;function n(v){return Math.round(v*1000)/1000;}switch(c.typename){case "SpotColor":return "Spot: "+c.spot.name+" / "+n(c.tint)+"%";case "CMYKColor":return "CMYK "+[n(c.cyan),n(c.magenta),n(c.yellow),n(c.black)].join(", ");case "RGBColor":return "RGB "+[n(c.red),n(c.green),n(c.blue)].join(", ");case "GrayColor":return "Gray "+n(c.gray)+"%";case "LabColor":return "Lab "+[n(c.l),n(c.a),n(c.b)].join(", ");default:return c.typename;}}catch(e){return "Unknown stroke";}}
  var palette=[], chosenIds={}, visibleIds=[];
  for(var ci=0;ci<candidates.length;ci++){
    var ca=candidates[ci], b=ca.b;allB=allB?union(allB,b):b;ca.colors=[];
    if(savedSource && /^__MASTER_CUT_ITEM__/.test(ca.item.name||""))chosenIds[ci]=true;
    for(var j=0;j<ca.paths.length;j++){var cl=colorLabel(ca.paths[j]);if(!selectedIndex(cl,ca.colors))ca.colors.push(cl);if(!selectedIndex(cl,palette))palette.push(cl);}
    ca.label=(ci+1)+" | "+(ca.item.layer ? ca.item.layer.name+" / " : "")+(ca.item.name||ca.item.typename)+" | "+f3(TOIN(b[2]-b[0]))+" x "+f3(TOIN(b[1]-b[3]))+" in | "+ca.colors.join("; ");
  }
  palette.sort();for(var i=0;i<palette.length;i++)colors.add("item",palette[i]);colors.selection=0;
  var rebuilding=false;
  function saveVisible(){if(rebuilding)return;for(var i=0;i<visibleIds.length;i++)delete chosenIds[visibleIds[i]];var sel=lb.selection;if(sel){if(sel.index!==undefined)sel=[sel];for(var i=0;i<sel.length;i++)chosenIds[visibleIds[sel[i].index]]=true;}}
  function picks(){var a=[];for(var i=0;i<candidates.length;i++)if(chosenIds[i])a.push(i);return a;}
  function refreshList(){rebuilding=true;lb.removeAll();visibleIds=[];var q=search.text.toLowerCase(), exact=colors.selection.index?colors.selection.text:null;for(var i=0;i<candidates.length;i++){var cs=candidates[i].colors,match=false;for(var j=0;j<cs.length;j++)if((!exact||cs[j]===exact)&&cs[j].toLowerCase().indexOf(q)>=0)match=true;if(!match)continue;visibleIds.push(i);var li=lb.add("item",candidates[i].label);li.selected=!!chosenIds[i];}rebuilding=false;redrawPicker();}
  function redrawPicker(){}
  search.onChanging=function(){saveVisible();refreshList();};colors.onChange=function(){saveVisible();refreshList();};allBtn.onClick=function(){for(var i=0;i<visibleIds.length;i++)chosenIds[visibleIds[i]]=true;refreshList();};
  function selectedIndex(i,a){for(var j=0;j<a.length;j++)if(a[j]===i)return true;return false;}
  lb.onChange=function(){if(!rebuilding){saveVisible();redrawPicker();}};
  refreshList();
  var pb=pw.add("group");pb.alignment="right";var po=pb.add("button",undefined,"Use selected contours",{name:"ok"});pb.add("button",undefined,"Cancel",{name:"cancel"});
  po.onClick=function(){saveVisible();var a=picks();if(!a.length){alert("Choose at least one cut contour.");return;}for(var j=0;j<a.length;j++)chosen.push(candidates[a[j]].item);pw.close(1);};
  stage("Contour list");if(pw.show()!==1)return;stage("Reading cut bounds");
  var cutBounds=chosen[0].geometricBounds.slice(0);
  for(var i=1;i<chosen.length;i++) cutBounds=union(cutBounds,chosen[i].geometricBounds);
  if(!(cutBounds[2]>cutBounds[0] && cutBounds[1]>cutBounds[3])){
    alert("The selected cut geometry needs a positive width and height.");return;
  }
  function tagChosen(){for(var i=0;i<chosen.length;i++){oldNames[i]=chosen[i].name;chosen[i].name=pickerTag+i;}}
  function restoreChosen(){for(var i=0;i<oldNames.length;i++)try{chosen[i].name=oldNames[i];}catch(e){}}
  $.global.__panelChosenOriginals=chosen;
  $.global.__panelChosenNames=[];
  for(var ci=0;ci<chosen.length;ci++) $.global.__panelChosenNames.push(chosen[ci].name);
  // overlay drawing
  var overlayName="__PANEL_PREVIEW__"+new Date().getTime()+"_"+Math.floor(Math.random()*1000000);
  function canEditLayer(layer){
    while(layer && layer.typename==="Layer"){
      if(layer.locked || !layer.visible)return false;
      layer=layer.parent;
    }
    return true;
  }

  function createOnLayer(name){
    var layer;
    try{
      layer=doc.layers.add();
      layer.locked=false;
      layer.visible=true;
      doc.activeLayer=layer;
      layer.name=name;
      return layer;
    }catch(error){
      if(layer)try{layer.remove();}catch(_){}
      throw error;
    }
  }

  function makeWorkingLayer(name){
    var current=doc.activeLayer, lastError;
    if(current && canEditLayer(current)){
      try{return createOnLayer(name);}
      catch(error){lastError=error;}
    }

    // The chosen artwork and contour are already captured. Clear UI selection for retries.
    doc.selection=null;
    for(var i=0;i<doc.layers.length;i++){
      var candidate=doc.layers[i];
      if(candidate===current || !canEditLayer(candidate))continue;
      try{
        doc.activeLayer=candidate;
        return createOnLayer(name);
      }catch(error){lastError=error;}
    }

    // Restore an existing layer's state immediately after creating the working layer.
    if(doc.layers.length){
      var base=doc.layers[0], locked=base.locked, visible=base.visible;
      try{
        base.locked=false;
        base.visible=true;
        doc.activeLayer=base;
        return createOnLayer(name);
      }catch(error){lastError=error;}
      finally{
        try{base.visible=visible;}catch(_){}
        try{base.locked=locked;}catch(_){}
      }
    }
    throw new Error("Creating "+name+": "+(lastError||"No editable layer found.")+
      "\nExit Isolation Mode if it is active, select an unlocked layer, and rerun Panelinator.");
  }

  function hasHeavyPanelArtwork(){
    var paths=0, points=0;
    function check(item){
      if(item.hidden || (item.typename==="Layer" && !item.visible))return false;
      if(item.typename==="PathItem" && !item.guides && !item.clipping){
        paths++;
        points+=item.pathPoints.length;
      }
      if(paths>=250 || points>=1800)return true;
      var items=item.typename==="CompoundPathItem" ? item.pathItems : item.pageItems;
      if(items)for(var i=0;i<items.length;i++){
        if(items[i].parent===item && check(items[i]))return true;
      }
      if(item.typename==="Layer"){
        for(var i=0;i<item.layers.length;i++)if(check(item.layers[i]))return true;
      }
      return false;
    }
    var i;
    for(i=0;i<doc.layers.length;i++){
      var layer=doc.layers[i];
      if(/^SIDE - /i.test(layer.name) && check(layer))return true;
    }
    paths=0;points=0;
    if(repaneling)for(i=0;i<selectedRoots.length;i++)if(check(selectedRoots[i]))return true;
    return false;
  }

  var overlay=null, rectRefs=[], labelRefs=[];
  var livePref=new File(Folder.userData.fsName+"/PanelinatorOptionalLive.txt");
  var warnedLivePref=false;
  function readLivePref(){
    try{
      if(!livePref.exists || !livePref.open("r"))return false;
      try{return /^\s*on\s*$/.test(livePref.read());}
      finally{livePref.close();}
    }catch(ignore){return false;}
  }
  function rememberLive(value){
    try{
      if(!livePref.open("w"))throw new Error(livePref.error);
      try{if(!livePref.write(value))throw new Error(livePref.error);}
      finally{livePref.close();}
    }catch(err){
      if(!warnedLivePref){
        warnedLivePref=true;
        alert("Could not save the Live Preview preference. This session will still work. "+err);
      }
    }
  }
  var canvasPreview=false, liveEnabled=readLivePref();
  var drawnWindows=null;
  function ensureOverlay(){
    if(overlay)return;
    overlay=makeWorkingLayer(overlayName);
    try{
      overlay.printable=false;
      try{overlay.zOrder(ZOrderMethod.BRINGTOFRONT);}catch(_){}
    }catch(error){
      clearOverlay();
      throw new Error("Preparing the preview layer: "+error);
    }
  }
  function clearOverlay(){
    if(overlay)try{overlay.locked=false;overlay.remove();}catch(_){}
    overlay=null;
    rectRefs=[];
    labelRefs=[];
    drawnWindows=null;
  }
  if(session)session.cleanup=clearOverlay;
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
        if (p === mask || (p.name||"").indexOf(pickerTag)===0) continue;
        try{ if (p.clipping) continue;
        try { if ((p.stroked && p.strokeColor.typename === "SpotColor" && /^cut[ _-]*contour$/i.test(p.strokeColor.spot.name)) || (p.filled && p.fillColor.typename === "SpotColor" && /^cut[ _-]*contour$/i.test(p.fillColor.spot.name))) continue; } catch(_){} }catch(_){}
        var b=null; try{ b=p.geometricBounds; }catch(_){ b=null; }
        if (!b) continue;
        if (_boundsNear(b, mb, tol)){
          try{ p.remove(); deleted++; }catch(_){}
        }
      }
    }catch(_){}
    return deleted;
  }

  function addOverlayBox(layer,b,c,label,i){
    var w=b[2]-b[0], h=b[1]-b[3];
    if(!(w>0 && h>0))return null;
    var box=layer.pathItems.rectangle(b[1],b[0],w,h);
    box.stroked=false;box.filled=true;box.fillColor=c;box.opacity=45;box.overprintFill=false;
    if(!label)label=layer.textFrames.add();
    label.contents="P"+(i+1);label.left=b[0]+IN(0.15);label.top=b[1]-IN(0.25);
    label.textRange.characterAttributes.fillColor=rgb(0,0,0);
    label.textRange.characterAttributes.size=12;
    return {box:box,label:label};
  }

  function ensureRect(i,b,color){
    if(rectRefs[i] && labelRefs[i] && b[2]>b[0] && b[1]>b[3]){
      var box=rectRefs[i];
      if(_boundsNear(box.geometricBounds,b,0.0001))return;
      box.setEntirePath([[b[0],b[1]],[b[2],b[1]],[b[2],b[3]],[b[0],b[3]]]);
      box.closed=true;
      labelRefs[i].left=b[0]+IN(0.15);
      labelRefs[i].top=b[1]-IN(0.25);
      return;
    }
    if(rectRefs[i])rectRefs[i].remove();
    var result=addOverlayBox(overlay,b,color,labelRefs[i],i);
    if(!result && labelRefs[i])labelRefs[i].remove();
    rectRefs[i]=result?result.box:null;
    labelRefs[i]=result?result.label:null;
  }
  function trimOverlays(n){
    for (var i=n;i<rectRefs.length;i++){ try{ rectRefs[i].remove(); }catch(_){ } }
    for (var j=n;j<labelRefs.length;j++){ try{ labelRefs[j].remove(); }catch(_){ } }
    rectRefs.length=n; labelRefs.length=n;
  }
  function spreadPanels(groups,windows,gap,vertical){
    var edge=vertical?0:1, opposite=vertical?2:3, direction=vertical?1:-1;
    var position=windows[groups[0].name][edge];
    for(var i=0;i<groups.length;i++){
      var bounds=windows[groups[i].name], shift=position-bounds[edge];
      if(shift)groups[i].translate(vertical?shift:0,vertical?0:shift,true,true,true,true);
      position+=bounds[opposite]-bounds[edge]+direction*gap;
    }
  }

  // Compare with the actual Illustrator paths immediately before handoff.
  // A rounded native coordinate is not an edit.
  function snapshotBoxes(state){
    state.baseline=[];
    for(var i=0;i<state.steps.length;i++){
      if(rectRefs[i])state.baseline[i]=rectRefs[i].geometricBounds.slice(0);
    }
  }
  function checkStoredSeams(state){
    if(!state || state.noOverlap || !(parseFloat(state.overlap)>=0.001))return;
    var tiny=[], names=[];
    for(var i=1;i<state.steps.length;i++){
      var n=state.customOverlaps[i];
      if(typeof n==="number" && n+(state.tails[i-1]||0)<0.001){
        tiny.push(i);names.push("P"+i+"/P"+(i+1));
      }
    }
    if(tiny.length && confirm("Saved overlaps below 0.001 in override the "+state.overlap+" in default at "+names.join(", ")+".\nRestore the default at these seams only? Choose No to keep them.")){
      for(var j=0;j<tiny.length;j++){
        state.customOverlaps[tiny[j]]=undefined;
        state.tails[tiny[j]-1]=0;
      }
    }
  }
  function readCanvasOverlaps(saved){
    var v=saved.orientation===0, edge=v?0:1, end=edge+2, sign=v?1:-1;
    var origin=cutBounds[edge], advance=0, edits=[], tails=saved.tails||[];
    var refs=rectRefs;
    for(var i=0;i<saved.steps.length;i++){
      var base=advance, before=saved.windows[i], actual;
      advance+=IN(saved.steps[i]);
      if(!refs[i]||!before)continue;
      try{actual=refs[i].geometricBounds.slice(0);}catch(_){continue;}
      var initial=(saved.baseline && saved.baseline[i])||before;
      var ds=sign*(actual[edge]-initial[edge]), de=sign*(actual[end]-initial[end]);
      if(!isFinite(ds)||!isFinite(de))continue;
      if(i>0 && Math.abs(ds)>=0.01)
        edits.push({panel:i,overlap:TOIN(clamp(base-sign*(before[edge]-origin)-ds,0,base))});
      // A translation retains the original leading-edge gesture. A resize
      // changes the trailing extension without moving the following panel.
      if(i+1<saved.steps.length && Math.abs(de)>=0.01 && Math.abs(de-ds)>=0.01){
        var extra=Math.max(0,sign*(before[end]-origin)+de-advance);
        tails[i]=extra>=0.01?TOIN(extra):0;
        if(tails[i]>0)edits.push({panel:-1});
      }
    }
    saved.tails=tails;
    if(!edits.length)return;
    if(saved.noOverlap){
      for(var j=1;j<saved.steps.length;j++)saved.customOverlaps[j]=0;
      saved.noOverlap=false;
    }
    for(var k=0;k<edits.length;k++)if(edits[k].panel>=0)saved.customOverlaps[edits[k].panel]=edits[k].overlap;
  }

  function saveOverlayTemplate(label,windows){
    var layer=makeWorkingLayer("Panel Overlay"+(label ? " - "+label : ""));
    layer.printable=false;
    try{
      for(var i=0;i<windows.length;i++){
        var color=pal[i%pal.length];
        addOverlayBox(layer,windows[i],rgb(color[0],color[1],color[2]),null,i);
      }
      layer.visible=false;
      return layer;
    }catch(error){layer.remove();throw error;}
  }

  var documentKey=doc.name;
  try{documentKey=doc.fullName.fsName;}catch(_){}
  var layoutKey=documentKey+"|"+cutBounds.join(",")+"|"+SF;
  var keyHash=0;
  for(var i=0;i<layoutKey.length;i++)keyHash=((keyHash<<5)-keyHash+layoutKey.charCodeAt(i))|0;
  var layoutFile=new File(Folder.userData.fsName+"/PanelinatorManualLayout_"+(keyHash>>>0)+".txt");
  var saveWarningShown=false;

  function encodeLayout(state){
    var values=[layoutKey,state.orientation,state.count,state.overlap,state.noOverlap?1:0,
      state.gap,state.manual?1:0,state.manualSpan,state.autoFit?1:0,state.maskMode,
      state.steps.join(","),state.customOverlaps.join(","),state.fieldText.join("\t"),
      (state.tails||[]).join(","),state.saveOverlay?1:0,0];
    for(var i=0;i<values.length;i++)values[i]=encodeURIComponent(String(values[i]));
    return values.join("\n");
  }

  function saveLayout(state){
    try{
      if(!layoutFile.open("w"))throw new Error(layoutFile.error);
      try{if(!layoutFile.write(encodeLayout(state)))throw new Error(layoutFile.error);}
      finally{layoutFile.close();}
    }catch(error){
      if(!saveWarningShown){
        saveWarningShown=true;
        alert("Panelinator could not remember this layout for the next run: "+error);
      }
    }
  }

  function loadLayout(){
    try{
      if(!layoutFile.exists || !layoutFile.open("r"))return null;
      try{return decodeLayout(layoutFile.read());}finally{layoutFile.close();}
    }catch(_){return null;}
  }

  function decodeLayout(text){
    try{
      var values=text.split(/\r?\n/);
      if(values.length!==16)return null;
      for(var i=0;i<values.length;i++)values[i]=decodeURIComponent(values[i]);
      if(values[0]!==layoutKey || !/^[01]$/.test(values[1]) || !/^[0-3]$/.test(values[9]))return null;
      var steps=values[10].split(","), fieldText=values[12].split("\t"), overrides=values[11].split(",");
      if(!steps.length || steps.length!==fieldText.length)return null;
      for(var i=0;i<steps.length;i++){
        steps[i]=Number(steps[i]);
        if(!isFinite(steps[i]) || steps[i]<=0)return null;
      }
      for(var i=0;i<overrides.length;i++){
        var n=Number(overrides[i]);
        overrides[i]=overrides[i]!=="" && isFinite(n) && n>=0 ? n : undefined;
      }
      var tails=values[13]?values[13].split(","):[];
      for(var t=0;t<tails.length;t++){
        var extra=Number(tails[t]);
        tails[t]=isFinite(extra)&&extra>0?extra:0;
      }
      return {tails:tails,orientation:Number(values[1]),count:values[2],overlap:values[3],noOverlap:values[4]==="1",
        gap:values[5],manual:values[6]==="1",manualSpan:values[7],autoFit:values[8]==="1",
        maskMode:Number(values[9]),steps:steps,customOverlaps:overrides,fieldText:fieldText,
        saveOverlay:values[14]==="1"};
    }catch(_){return null;}
  }

  function layoutFromBoxes(boxes){
    if(!boxes.length)return null;
    var tolerance=0.1, vertical=true,horizontal=true;
    function near(a,b){return Math.abs(a-b)<=tolerance;}
    for(var i=0;i<boxes.length;i++){
      var b=boxes[i];
      if(!near(b[1],cutBounds[1]) || !near(b[3],cutBounds[3]))vertical=false;
      if(!near(b[0],cutBounds[0]) || !near(b[2],cutBounds[2]))horizontal=false;
    }
    if(!vertical && !horizontal)return null;
    var edge=vertical?0:1, endEdge=vertical?2:3, direction=vertical?1:-1;
    boxes.sort(function(a,b){return direction*(a[endEdge]-b[endEdge]);});
    if(!near(boxes[0][edge],cutBounds[edge]) ||
       !near(boxes[boxes.length-1][endEdge],cutBounds[endEdge]))return null;
    var state={orientation:vertical?0:1,count:String(boxes.length),overlap:String(DEFAULT_OVL),
      noOverlap:true,gap:String(DEFAULT_GAP),manual:false,manualSpan:"",autoFit:true,maskMode:0,
      steps:[],customOverlaps:[],fieldText:[],saveOverlay:true};
    var previous=cutBounds[edge];
    for(var i=0;i<boxes.length;i++){
      var b=boxes[i], width=direction*(b[endEdge]-previous);
      var overlap=direction*(previous-b[edge]);
      if(width<=0 || overlap < -tolerance)return null;
      var step=TOIN(width);
      state.steps.push(step);
      state.fieldText.push(f3(step));
      if(i>0){
        state.customOverlaps[i]=TOIN(Math.max(0,overlap));
        if(overlap>0.01)state.noOverlap=false;
      }
      previous=b[endEdge];
    }
    return state;
  }

  function findRecoverablePreview(){
    var fallback=null;
    for(var i=0;i<doc.layers.length;i++){
      var layer=doc.layers[i];
      if(layer===overlay || layer.printable!==false || !/^__PANEL_PREVIEW__(?:\d+_\d+)?$/.test(layer.name))continue;
      var boxes=[],labels=0;
      for(var j=0;j<layer.pageItems.length;j++){
        var item=layer.pageItems[j];
        if(item.typename==="TextFrame" && /^P\d+$/.test(item.contents))labels++;
        if(item.typename!=="PathItem" || !item.filled || item.stroked || !item.closed || item.pathPoints.length!==4)continue;
        if(item.note && item.note.indexOf("PanelinatorLayout\n")===0){
          var exact=decodeLayout(item.note.substring("PanelinatorLayout\n".length));
          if(exact)return {layer:layer,state:exact,exact:true};
        }
        boxes.push(item.geometricBounds.slice(0));
      }
      if(!fallback && labels===boxes.length){
        var state=layoutFromBoxes(boxes);
        if(state)fallback={layer:layer,state:state,exact:false};
      }
    }
    return fallback;
  }

  var recoveredPreview=null;

  function showPanelDialog(saved){
    // --- Dialog UI ---
    stage("Building size controls");
    var dlg = new Window('dialog','Panelinator — Panel Preview');
    dlg.alignChildren='fill'; dlg.margins=10; dlg.spacing=8;

    var pTop = dlg.add('panel', undefined, 'Layout'); pTop.margins=8; pTop.spacing=6; pTop.orientation='column';
    var gSel = pTop.add('group'); var cbSel = gSel.add('checkbox', undefined, 'Use selection only'); cbSel.value = true; cbSel.enabled=false;
    var gOrient = pTop.add('group'); gOrient.add('statictext', undefined, 'Orientation:'); var ddOrient = gOrient.add('dropdownlist', undefined, ['Vertical (L→R)','Horizontal (T→B)']); ddOrient.selection=0;
    var gN = pTop.add('group'); gN.add('statictext', undefined, '# Panels:'); var eN = gN.add('edittext', undefined, String(DEFAULT_N)); eN.characters=4;
    var overlapPref=new File(Folder.userData.fsName+"/PanelinatorArtworkMasksOverlap.txt");
    var lastOverlap=String(DEFAULT_OVL);
    try{
      if(overlapPref.exists && overlapPref.open("r")){
        var savedOverlap=overlapPref.read();
        overlapPref.close();
        if(/^\s*(?:\d+(?:\.\d*)?|\.\d+)\s*$/.test(savedOverlap)) lastOverlap=savedOverlap;
      }
    }catch(_){}
    var gOv = pTop.add('group'); gOv.add('statictext', undefined, 'Overlap (in):'); var eOv = gOv.add('edittext', undefined, lastOverlap); eOv.characters=6;
    function rememberOverlap(){
      if(!/^\s*(?:\d+(?:\.\d*)?|\.\d+)\s*$/.test(eOv.text)) return;
      try{if(overlapPref.open("w")){overlapPref.write(eOv.text);overlapPref.close();}}catch(_){}
    }
    var cbNoOverlap = gOv.add('checkbox', undefined, 'No overlap'); cbNoOverlap.value = false;
    var tails=saved && saved.tails?saved.tails.slice(0):[];
    var customOverlaps=saved ? saved.customOverlaps.slice(0) : [];
    var customRow=pTop.add("group");
    var customStatus=customRow.add("statictext",undefined,"");
    customStatus.characters=36;
    var resetOverlaps=customRow.add("button",undefined,"Reset Custom Overlaps");
    resetOverlaps.onClick=function(){customOverlaps=[];tails=[];livePreview(true);};
    var gGap = pTop.add('group'); gGap.add('statictext', undefined, 'Panel gap (in):'); var eGap = gGap.add('edittext', undefined, String(DEFAULT_GAP)); eGap.characters=6;

    var gMan = pTop.add('group'); var cbManual = gMan.add('checkbox', undefined, 'Manual PRINTABLE span (sum of panels, in):');
    var eManual = gMan.add('edittext', undefined, ''); eManual.characters=8; cbManual.value=false; eManual.enabled=false;
    cbManual.onClick=function(){ eManual.enabled=cbManual.value; livePreview(); };

    var gAuto = pTop.add('group'); var cbAuto = gAuto.add('checkbox', undefined, 'Auto-fit last panel to target/edge'); cbAuto.value=true;

    var maskPanel=dlg.add("panel",undefined,"Existing clipping masks");maskPanel.alignChildren="left";
    var maskMode=maskPanel.add("dropdownlist",undefined,["Auto: Keep inset and nested masks","Manually choose masks to release","Release all masks","Preserve all masks"]);
    maskMode.selection=0;

    var stats = dlg.add('panel', undefined, 'Math (live)'); stats.margins=8; stats.spacing=6; stats.alignChildren='left';
    var tSpan   = stats.add('statictext', undefined, 'Cut span: — in');
    var tTarget = stats.add('statictext', undefined, 'Target printable: — in');
    var tUsed   = stats.add('statictext', undefined, 'Sum of steps: — in');
    var tRemain = stats.add('statictext', undefined, 'Remaining to target: — in');
    var liveBox=dlg.add("checkbox",undefined,"Live Preview (Tab or leave a field to update)");
    var ready=false,painting=false;
    liveBox.value=liveEnabled;
    liveBox.onClick=function(){
      liveEnabled=liveBox.value;
      if(liveEnabled)livePreview(true);
      else {rememberLive("off");clearOverlay();app.redraw();}
    };
    var stepsPanel = dlg.add('panel', undefined, 'Panel Steps (PRINTABLE widths in inches)'); stepsPanel.margins=8; stepsPanel.spacing=6; stepsPanel.alignChildren='fill';
    var list=stepsPanel.add('group');
    list.orientation='row';
    list.alignChildren=['left','top'];
    list.spacing=14;
    var panelsPerColumn=12;
    var gBtns = stepsPanel.add('group'); gBtns.alignment='right'; var bEq=gBtns.add('button',undefined,'Equalize'); var bAdd=gBtns.add('button',undefined,'Add'); var bRem=gBtns.add('button',undefined,'Remove Last');

    var run = dlg.add('group'); run.alignment='right';
    var bInspect=session ? run.add('button',undefined,'Inspect Canvas') : null; var bGen = run.add('button',undefined,'Generate'); var bClose = run.add('button',undefined,'Close');

    function parseF(s){ var m = String(s||'').match(/-?\d*\.?\d+/); return m ? parseFloat(m[0])||0 : 0; }

    var saveOverlay=saved ? saved.saveOverlay : true;

    var stepFields=[], steps=[], seamFields=[];
    function outputGap(){
      return IN(/^\s*$/.test(eGap.text) ? DEFAULT_GAP : Math.max(0,parseF(eGap.text)));
    }
    eGap.onChange=function(){livePreview(true);};
    function compute(){
      var N = Math.max(1, Math.round(parseF(eN.text) || DEFAULT_N));
      var ovEntered = parseF(eOv.text);
      var ov = cbNoOverlap.value ? 0 : Math.max(0, isFinite(ovEntered) ? ovEntered : DEFAULT_OVL);
      var b = cutBounds;
      var spanIn = (ddOrient.selection.index===0) ? TOIN(b[2]-b[0]) : TOIN(b[1]-b[3]); // width or height
      // Panel step values are advances across the artwork. Overlap changes clip size/position,
      // not the total advance required to cover the selected span.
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
    function rebuild(savedFieldText,deferCanvas){
      for (var i=list.children.length-1;i>=0;i--) list.remove(list.children[i]);
      stepFields.length=0;seamFields=[];
      var column;
      for(var k=0;k<steps.length;k++){
        if(k%panelsPerColumn===0){
          column=list.add('group');
          column.orientation='column';
          column.alignChildren='left';
          column.spacing=3;
        }
        var row=column.add('group');
        row.spacing=6;
        var label=row.add('statictext',undefined,'P'+(k+1)+':');
        label.characters=5;
        var ed=row.add('edittext',undefined,savedFieldText ? savedFieldText[k] : f3(steps[k]));
        ed.characters=7;
        stepFields.push(ed);
        var seamText=row.add("statictext",undefined,"");
        seamText.characters=17;
        seamFields.push(seamText);
        (function(idx,edr){
          function updateStep(deferCanvas){
            var v=parseF(edr.text);
            steps[idx]=Math.max(MIN_STEP,v);
            livePreview(false,deferCanvas);
          }
          edr.onChanging=function(){updateStep(true);};
          edr.onChange=function(){updateStep(false);};
        })(k,ed);
      }
      dlg.layout.layout(true);
      livePreview(!!savedFieldText,deferCanvas);
    }
    function equalize(deferCanvas){
      var S=compute(); if(customOverlaps.length>S.N)customOverlaps.length=S.N; if(tails.length>=S.N)tails.length=S.N-1; var each=S.target/S.N; steps=[]; for (var i=0;i<S.N;i++) steps.push(each); rebuild(null,deferCanvas===true);
    }
    bEq.onClick=equalize;
    bAdd.onClick=function(){ steps.push( steps.length ? steps[steps.length-1] : 10 ); eN.text=String(steps.length); rebuild(); };
    bRem.onClick=function(){ if (steps.length>1){ steps.pop(); if(tails.length>=steps.length)tails.length=steps.length-1; if(customOverlaps.length>steps.length)customOverlaps.length=steps.length; eN.text=String(steps.length); rebuild(); } };

    eN.onChange=function(){if(compute().N!==steps.length)equalize();else livePreview();};
    eOv.onChanging=function(){livePreview(true,true);};
    eOv.onChange=function(){rememberOverlap();livePreview(true);};
    cbNoOverlap.onClick=function(){
      rememberOverlap();
      eOv.enabled = !cbNoOverlap.value;
      livePreview(true);
    };
    eManual.onChanging=function(){if(cbManual.value)livePreview(false,true);};
    eManual.onChange=function(){if(cbManual.value)livePreview();};
    cbSel.onClick=function(){ equalize(); };
    cbAuto.onClick=function(){ livePreview(); };
    

    if(saved){
      ddOrient.selection=saved.orientation;
      eN.text=saved.count;
      eOv.text=saved.overlap;
      cbNoOverlap.value=saved.noOverlap;
      eOv.enabled=!saved.noOverlap;
      eGap.text=saved.gap;
      cbManual.value=saved.manual;
      eManual.text=saved.manualSpan;
      eManual.enabled=saved.manual;
      cbAuto.value=saved.autoFit;
      maskMode.selection=saved.maskMode;
      steps=saved.steps.slice(0);
      rebuild(saved.fieldText);
    }else equalize();

    ddOrient.onChange=function(){ customOverlaps=[];tails=[];equalize(); };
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

    function panelWindows(S,vertical){
      var windows=[], advance=0;
      var span=vertical ? S.R-S.L : S.T-S.B;
      for(var i=0;i<steps.length;i++){
        var overlap=(cbNoOverlap.value || typeof customOverlaps[i]!=="number") ? S.ov : customOverlaps[i];
        var start=Math.max(0,advance-IN(overlap));
        advance+=IN(steps[i]);
        var end=i===steps.length-1 ? span : advance;
        if(i<steps.length-1 && !cbNoOverlap.value && tails[i]>0)
          end=Math.min(span,advance+IN(tails[i]));
        windows.push(vertical ? [S.L+start,S.T,S.L+end,S.B] : [S.L,S.T-start,S.R,S.T-end]);
      }
      return windows;
    }

    function sharedArea(a,b){
      return [Math.max(a[0],b[0]),Math.min(a[1],b[1]),Math.min(a[2],b[2]),Math.max(a[3],b[3])];
    }
    function seamWidth(a,b,v){
      var r=sharedArea(a,b);
      return TOIN(v?r[2]-r[0]:r[1]-r[3]);
    }
    function seamCaption(n){
      return n<0?"GAP "+f3(-n)+" in":n===0?"0 in":n<0.0005?"<0.001 in":f3(n)+" in";
    }
    function drawPreview(windows){
      var signature=windows.join(";");
      if(drawnWindows===signature)return;
      if(liveEnabled)stage("Live preview update");
      try{
        ensureOverlay();
        overlay.locked=false;
        overlay.visible=true;
        doc.activeLayer=overlay;
        for(var i=0;i<windows.length;i++){
        var b=windows[i];
        var color=pal[i%pal.length];
        ensureRect(i,b,rgb(color[0],color[1],color[2]));
      }
      trimOverlays(windows.length);
      drawnWindows=signature;
      app.redraw();
      }catch(error){throw new Error("Drawing the panel preview: "+error);}
    }

    function livePreview(keepPanelSizes,deferCanvas){
      var S=compute();
      if(!steps.length)return;
      if(cbAuto.value && keepPanelSizes!==true)setLastField(computeLastPrintableUsed(S));
      refreshStats();
      var count=0;
      for(var i=1;i<steps.length;i++)if(typeof customOverlaps[i]==="number" || tails[i-1]>0)count++;
      customStatus.text=count ? count+" custom overlap"+(count===1?"":"s")+(cbNoOverlap.value?" (paused)":"") : "Using the default overlap";
      resetOverlaps.enabled=count>0;
      var vertical=ddOrient.selection.index===0, ranges=panelWindows(S,vertical);
      var nearZero=0;
      for(var k=0;k<seamFields.length;k++){
        if(k>0 && seamWidth(ranges[k-1],ranges[k],vertical)<0.001)nearZero++;
        seamFields[k].text=k===0?"Overlap before":seamCaption(seamWidth(ranges[k-1],ranges[k],vertical));
      }
      if(cbNoOverlap.value)customStatus.text="No overlap is checked";
      else if(nearZero && S.ov>=0.001)customStatus.text=nearZero+" seam(s) below 0.001 in";
      else if(S.ov===0 && !count)customStatus.text="Default overlap is zero";
      if(ready && liveEnabled && !painting && deferCanvas!==true){
        painting=true;
        try{
          var next=ranges;
          for(var q=0;q<next.length;q++){
            var b=next[q];
            if(!(b[2]>b[0] && b[1]>b[3])){customStatus.text="Invalid size - preview paused";return;}
          }
          // A terminated Illustrator process leaves the setting disabled.
          if(drawnWindows!==next.join(";")){
            rememberLive("drawing");
            drawPreview(next);
            rememberLive("on");
          }
        }catch(err){
          liveEnabled=false;liveBox.value=false;rememberLive("off");
          stage("Live preview error: "+err);
          clearOverlay();
          alert("Live Preview was turned off. "+err);
        }finally{painting=false;}
      }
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

    function directChildren(g){
      var a=[]; for(var i=0;i<g.pageItems.length;i++) if(g.pageItems[i].parent===g) a.push(g.pageItems[i]); return a;
    }
    function ownMask(g){
      var a=directChildren(g); for(var i=0;i<a.length;i++) if(_isClipItem(a[i])) return a[i]; return null;
    }
    var maskTag="__PP_MASK_"+new Date().getTime()+"_", maskChoices=[], maskOldNames=[];
    function maskCandidates(src,S){
      var a=[], bounds=[S.L,S.T,S.R,S.B], tol=0.05;
      function walk(g,nested){
        if(g.typename!=="GroupItem")return;
        var m=g.clipped?ownMask(g):null;
        if(m){
          var b=m.geometricBounds.slice(0), edge=!nested && (repaneling ? m.name==="__PP_OUTER_PANEL_MASK__" : _boundsNear(b,bounds,tol));
          a.push({group:g,mask:m,b:b,edge:edge,nested:nested});
        }
        var kids=directChildren(g); for(var i=0;i<kids.length;i++) walk(kids[i],nested||!!m);
      }
      for(var i=0;i<src.length;i++)walk(src[i],false); return a;
    }
    function chooseMasks(src,S,mode){
      maskChoices=[];maskOldNames=[];
      if(mode===3)return true;
      var a=maskCandidates(src,S), ids=[];
      if(mode===1 && a.length){
        var w=new Window("dialog","Choose clipping masks to release");w.orientation="column";w.alignChildren="fill";
        w.add("statictext",undefined,"Selected masks will be released. Unselected masks stay intact.");
        var r=w.add("group"), list=r.add("listbox",undefined,[],{multiselect:true});list.preferredSize=[420,280];
        var pv=r.add("panel",undefined,"Mask bounds preview");pv.preferredSize=[300,280];
        for(var i=0;i<a.length;i++){var b=a[i].b;var li=list.add("item",(i+1)+" | "+(a[i].group.name||"Clipping group")+" | "+f3(TOIN(b[2]-b[0]))+" x "+f3(TOIN(b[1]-b[3]))+" in | "+(a[i].edge?"Exterior":a[i].nested?"Nested":"Internal / partial"));li.selected=false;}
        function selected(){var z=list.selection||[];if(z.index!==undefined)z=[z];var out=[];for(var j=0;j<z.length;j++)out.push(z[j].index);return out;}
        pv.onDraw=function(){var g=this.graphics, W=this.size.width,H=this.size.height, bb=[S.L,S.T,S.R,S.B];for(var j=0;j<a.length;j++)bb=union(bb,a[j].b);var sc=Math.min((W-24)/Math.max(1,bb[2]-bb[0]),(H-40)/Math.max(1,bb[1]-bb[3]));function rect(b,col,weight){g.newPath();g.rectPath(12+(b[0]-bb[0])*sc,25+(bb[1]-b[1])*sc,(b[2]-b[0])*sc,(b[1]-b[3])*sc);g.strokePath(g.newPen(g.PenType.SOLID_COLOR,col,weight));}rect([S.L,S.T,S.R,S.B],[0.4,0.4,0.4,1],1);var sel=selected();for(var j=0;j<a.length;j++)rect(a[j].b,selectedIndex(j,sel)?[0.12,0.48,0.95,1]:[0.6,0.6,0.6,1],selectedIndex(j,sel)?2:1);};
        list.onChange=function(){try{pv.notify("onDraw");}catch(e){}w.update();};
        w.add("statictext",undefined,"Blue = release; gray = preserve. Preview shows bounding boxes.");
        var buttons=w.add("group");buttons.add("button",undefined,"Apply",{name:"ok"});buttons.add("button",undefined,"Cancel",{name:"cancel"});if(w.show()!==1)return false;ids=selected();
      }else for(var i=0;i<a.length;i++)if(mode===2 || (mode===0 && a[i].edge))ids.push(i);
      maskChoices=[];maskOldNames=[];for(var j=0;j<ids.length;j++)maskChoices.push(a[ids[j]].group);return true;
    }
    function tagMasks(){for(var i=0;i<maskChoices.length;i++){maskOldNames[i]=maskChoices[i].name;maskChoices[i].name=maskTag+i;}}
    function restoreMasks(){for(var i=0;i<maskOldNames.length;i++)try{maskChoices[i].name=maskOldNames[i];}catch(e){}}
    function stripExistingClips(container){
      var kids=directChildren(container);
      for(var i=0;i<kids.length;i++){
        var g=kids[i];
        if(g.typename!=="GroupItem"){
          if(/^__(?:PANEL_CUT|MASTER_CUT_ITEM)__/.test(g.name||""))g.remove();
          continue;
        }
        stripExistingClips(g);
        var name=g.name||"";if(name.indexOf(maskTag)!==0)continue;
        var idx=parseInt(name.substring(maskTag.length),10), m=ownMask(g);
        // Release in place: keep stacking, group attributes and unselected nested masks.
        if(g.clipped && m){g.clipped=false;if(m.typename==="PathItem")m.clipping=false;else for(var j=0;j<m.pathItems.length;j++)m.pathItems[j].clipping=false;m.remove();}
        g.name=maskOldNames[idx]||"";
      }
    }

    function collectSrcItems(S){
      var arr=[];
      function pushIf(it){
        try{ var lay = it.layer; if (lay && lay.name.indexOf("__PANEL_PREVIEW__")===0) return; }catch(_){ }
        if (!it.locked && !it.hidden && !selectedIndex(it,arr)) arr.push(it);
      }
      for(var i=0;i<selectedRoots.length;i++){
        var root=selectedRoots[i];
        if(!inMasterLayer(root) && (!/^__(?:PANEL_CUT|MASTER_CUT_ITEM)__/.test(root.name||"") || selectedIndex(root,chosen)))pushIf(root);
      }
      for(var i=0;i<chosen.length;i++){
        if(inMasterLayer(chosen[i]))pushIf(chosen[i]);
      }
      return arr;
    }

    function removeMasterCutCopies(container){
      var kids=directChildren(container);
      for(var i=kids.length-1;i>=0;i--){
        var item=kids[i];
        var name=item.name||"";
        if(name.indexOf(pickerTag)===0 || /^__(?:PANEL_CUT|MASTER_CUT_ITEM)__/.test(name)){
          item.remove();
        }else if(item.typename==="GroupItem"){
          removeMasterCutCopies(item);
          if(!item.pageItems.length)item.remove();
        }
      }
    }

    function saveMasterArt(src){
      var layer=makeWorkingLayer("__MASTER_ART__");
      try{
        for(var i=0;i<src.length;i++){
          var item=src[i];
          if(!selectedIndex(item,chosen))item.duplicate(layer,ElementPlacement.PLACEATEND);
        }
        removeMasterCutCopies(layer);
        if(!layer.pageItems.length){layer.remove();return null;}
        return layer;
      }catch(error){
        layer.remove();
        throw error;
      }
    }

    function outputOptions(){
      var output=new Window("dialog","Panel Output");
      output.alignChildren="left";
      var save=output.add("checkbox",undefined,"Save the panel overlay as a nonprinting layer");
      save.value=saveOverlay;
      var buttons=output.add("group");
      buttons.add("button",undefined,"Generate",{name:"ok"});
      buttons.add("button",undefined,"Back",{name:"cancel"});
      if(output.show()!==1)return false;
      saveOverlay=save.value;
      return true;
    }

    bGen.onClick = function(){stage("Generate clicked");
      if(!app.documents.length || app.activeDocument!==doc){
        alert("Return to the Illustrator document used for this preview before generating panels.");
        return;
      }
      saveLayout(captureLayout());
      if(!outputOptions())return;
      saveLayout(captureLayout());
      var S = compute();
      var cutWindows=panelWindows(S,ddOrient.selection.index===0);
      if(!cbNoOverlap.value){
        var zero=[];
        for(var z=1;z<cutWindows.length;z++){
          if(seamWidth(cutWindows[z-1],cutWindows[z],ddOrient.selection.index===0)<0.001)zero.push("P"+z+"/P"+(z+1));
        }
        if(zero.length && !confirm("Overlap below 0.001 in at "+zero.join(", ")+". Generate anyway?"))return;
      }
      var gap=outputGap();
      var src   = collectSrcItems(S);
      if(!src.length){
        alert("The original preview selection is unavailable. Close this preview and select the artwork and cut again.");
        return;
      }
      if(!chooseMasks(src,S,maskMode.selection.index)) return;
      rememberOverlap();
      $.global.__panelSourceItems = src.slice(0);
      var windows={};
      var currentPanels={doc:doc, groups:[]};
      $.global.__panelBleedTargets=currentPanels;

      var savedTemplate=null;
      if(saveOverlay){
        try{savedTemplate=saveOverlayTemplate(session && session.sideLabel,cutWindows);}
        catch(error){alert("Could not save the panel overlay: "+error);return;}
      }
      clearOverlay();

      var masterArt=null;
      try {
      tagChosen();
      masterArt=saveMasterArt(src);
      tagMasks();
      if (ddOrient.selection.index===0){
        // ===== Vertical build (L -> R) =====
        for (var i=0;i<cutWindows.length;i++){
          var x=cutWindows[i][0], x2=cutWindows[i][2];

          var layer=makeWorkingLayer("Panel_"+("0"+(i+1)).slice(-2));
          var clipGrp = layer.groupItems.add(); clipGrp.name = layer.name + "_CLIPPED";

          for (var k=0;k<src.length;k++){ try{ src[k].duplicate(clipGrp, ElementPlacement.PLACEATEND); }catch(_){ } }

          // Remove any pre-existing clipping masks inside the duplicated art, then apply our panel mask
          stripExistingClips(clipGrp);

          var mask = clipGrp.pathItems.rectangle(S.T, x, x2-x, S.T - S.B);
          mask.name="__PP_OUTER_PANEL_MASK__"; mask.stroked=false; mask.filled=!!masterArt; mask.clipping=true; clipGrp.clipped=true;
          // Preserve original art paths, including those matching mask bounds.

          currentPanels.groups.push(clipGrp);
          windows[clipGrp.name]=mask.geometricBounds.slice(0);
        }
      } else {
        // ===== Horizontal build (T -> B) =====
        for (var i2=0;i2<cutWindows.length;i2++){
          var y=cutWindows[i2][1], hPrintable=y-cutWindows[i2][3];

          var layerH=makeWorkingLayer("Panel_"+("0"+(i2+1)).slice(-2));
          var clipGrpH = layerH.groupItems.add(); clipGrpH.name = layerH.name + "_CLIPPED";

          for (var k2=0;k2<src.length;k2++){ try{ src[k2].duplicate(clipGrpH, ElementPlacement.PLACEATEND); }catch(_){ } }

          // Remove any pre-existing clipping masks inside the duplicated art, then apply our panel mask
          stripExistingClips(clipGrpH);

          var maskH = clipGrpH.pathItems.rectangle(y, S.L, S.R - S.L, hPrintable);
          maskH.name="__PP_OUTER_PANEL_MASK__"; maskH.stroked=false; maskH.filled=!!masterArt; maskH.clipping=true; clipGrpH.clipped=true;
          addOutlineFromMask(maskH, clipGrpH, 1);

          currentPanels.groups.push(clipGrpH);
          windows[clipGrpH.name]=maskH.geometricBounds.slice(0);
        }
      }
      spreadPanels(currentPanels.groups,windows,gap,ddOrient.selection.index===0);
      if(masterArt)masterArt.visible=false;
      } catch(error) {
        if(masterArt)try{masterArt.remove();}catch(_){}
        if(savedTemplate)try{savedTemplate.remove();}catch(_){}
        alert("Could not generate panels: "+error);
        dlg.close(0);
        return;
      } finally { restoreMasks(); restoreChosen(); }
      if(session)session.savedOverlay=savedTemplate;
      $.global.__panelGenerated=true;
      dlg.close(1);

    };

    var paused=null;

    function captureLayout(){
      var fieldText=[];
      for(var i=0;i<stepFields.length;i++)fieldText.push(stepFields[i].text);
      return {
        orientation:ddOrient.selection.index,
        count:eN.text,
        overlap:eOv.text,
        noOverlap:cbNoOverlap.value,
        gap:eGap.text,
        manual:cbManual.value,
        manualSpan:eManual.text,
        autoFit:cbAuto.value,
        maskMode:maskMode.selection.index,
        steps:steps.slice(0),
        tails:tails.slice(0),customOverlaps:customOverlaps.slice(0),
        windows:panelWindows(compute(),ddOrient.selection.index===0),
        fieldText:fieldText,
        saveOverlay:saveOverlay
      };
    }

    function pausePreview(){
      livePreview(true);
      paused=captureLayout();
      saveLayout(paused);
      dlg.close(2);
    }
    if(session)bInspect.onClick=pausePreview;

    bClose.onClick=function(){dlg.close(0);};
    dlg.onClose=function(){saveLayout(captureLayout());return true;};
    dlg.onShow=function(){stage("Size controls open");};
    dlg.layout.layout(true);
    dlg.center();
    stage("Showing sizes");
    ready=true;
    if(liveEnabled)livePreview(true);
    dlg.show();
    ready=false;
    if(paused){
      stage("Inspect: drawing boxes");
      canvasPreview=true;
      drawPreview(paused.windows);
      snapshotBoxes(paused);
      stage("Inspect: boxes ready");
    }
    return paused;
  }

  function finishPreview(){
    clearOverlay();
    if(session)session.finish();
  }

  function runPreview(saved){
    var paused=null;
    try{paused=showPanelDialog(saved);}catch(error){stage("Error "+error+" line "+error.line);throw error;}
    finally{if(!paused)finishPreview();}
    if(!paused)return;
    session.resume=function(){
      var open=false;
      for(var i=0;i<app.documents.length;i++){
        if(app.documents[i]===doc){open=true;break;}
      }
      if(!open){
        clearOverlay();
        session.finish();
        alert("The preview document was closed. Run the launcher again to start a new preview.");
        return;
      }
      if(app.activeDocument!==doc){
        alert("Switch back to the document you were paneling, then run the launcher again.");
        return;
      }
      try{
        if(canvasPreview){
          stage("Reading canvas edits");
          doc.selection=null;
          readCanvasOverlaps(paused);
          saveLayout(paused);
          stage("Removing temporary preview");
          clearOverlay();
          canvasPreview=false;
          stage("Returning to controls");
        }
      }catch(error){
        alert("Could not read preview edits. The preview is still paused. "+error);
        return;
      }
      session.resume=null;
      drawnWindows=null;
      saveLayout(paused);
      runPreview(paused);
    };
  }

  stage("Loading manual settings");
  var remembered=loadLayout();
  checkStoredSeams(remembered);
  runPreview(remembered);

})();