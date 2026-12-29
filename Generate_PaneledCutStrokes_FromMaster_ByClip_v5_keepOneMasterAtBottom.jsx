#target illustrator
/*
  Generate_PaneledCutStrokes_FromMaster_ByClip_v1.jsx

  Uses panel clip rectangles to slice a MASTER cut into per-panel cut strokes.

  Steps per panel:
    - Build panel window rectangle from clip mask bounds
    - Duplicate master cut
    - If master is stroke-only, Outline Stroke to create filled geometry
    - Group (rect + filled cut) so Pathfinder behaves
    - Live Pathfinder Intersect -> Expand -> Ungroup
    - Move intersection result into __CUT__ and normalize to stroke-only (CutContour spot if present)
    - Delete temp objects (and optionally delete the master)

  This is meant to feed into your existing Panel Bundler script afterward.
*/

(function () {
  if (app.documents.length === 0) { alert("Open a document first."); return; }
  var doc = app.activeDocument;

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


  // ---------------- SETTINGS ----------------
  var PANEL_NAME_RE = /^panel[\s_\-]*\d+$/i;

  var OUT_LAYER_NAME = "__CUT__";
  var TEMP_LAYER_NAME = "__TEMP_CUT_INTERSECT__";


  // Keep ONE master cut for future ops (moved/duplicated into this layer and sent to bottom)
  var MASTER_LAYER_NAME = "__MASTER_CUT__";
  var CUT_SPOT_NAME = "CutContour";
  var CUT_STROKE_PT = 1;

  var DELETE_MASTER_SOURCE = true;  // delete master after generation (default for production)
  var KEEP_ONE_MASTER_CUT = true; // if true, preserves exactly one master cut in MASTER_LAYER_NAME (and still deletes other stray masters)
  var DELETE_PANEL_CUT_COPIES = true; // ALSO remove cut-shape copies buried inside Panel_* clip groups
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
        if (!lyr || inCompletedSide(lyr)) continue;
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
    for(var i=0;i<panelLayer.groupItems.length;i++){
      var g=panelLayer.groupItems[i];if(g.parent!==panelLayer || !g.clipped || g.name!==panelLayer.name+"_CLIPPED")continue;
      for(var j=0;j<g.pathItems.length;j++){var q=g.pathItems[j];if(q.parent===g && q.clipping && q.closed)return q;}
    }return null;
  }

  function makeRectFromBounds(b, layer){
    var left = b[0], top = b[1], right = b[2], bottom = b[3];
    var w = right - left;
    var h = top - bottom;
    var r = doc.pathItems.rectangle(top, left, w, h);
    r.move(layer, ElementPlacement.PLACEATEND);
    return r;
  }

  function getCutStrokeColor(){
    try{
      var sp;try{sp=doc.spots.getByName(CUT_SPOT_NAME);}catch(e){sp=doc.spots.add();sp.name=CUT_SPOT_NAME;sp.colorType=ColorModel.SPOT;var mag=new CMYKColor();mag.cyan=0;mag.magenta=100;mag.yellow=0;mag.black=0;sp.color=mag;}
      var sc = new SpotColor();
      sc.spot = sp; sc.tint = 100;
      return sc;
    }catch(_){
      var c = new RGBColor(); c.red=255; c.green=0; c.blue=255;
      return c;
    }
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

  function ensureFilledFromStroke(item, tempLayer){
    // If item is stroke-only (PathItem/CompoundPath/Group), Outline Stroke and return filled geometry.
    // Returns a pageItem that is suitable for Pathfinder (usually a PathItem/CompoundPath/Group).
    function isStrokeOnly(it){
      try{
        if (it.typename === "PathItem"){
          return (it.stroked && !it.filled);
        }
        if (it.typename === "CompoundPathItem"){
          if (!it.pathItems || it.pathItems.length === 0) return false;
          var anyStroke = false, anyFill = false;
          for (var i=0;i<it.pathItems.length;i++){
            var p = it.pathItems[i];
            if (!p) continue;
            if (p.stroked) anyStroke = true;
            if (p.filled)  anyFill = true;
          }
          return (anyStroke && !anyFill);
        }
        if (it.typename === "GroupItem"){
          // treat as stroke-only if all paths inside are stroke-only (and at least one path exists)
          var found = false;
          for (var j=0;j<it.pageItems.length;j++){
            var child = it.pageItems[j];
            if (!child) continue;
            var t=""; try{ t=child.typename; }catch(_){ t=""; }
            if (t==="PathItem" || t==="CompoundPathItem" || t==="GroupItem"){
              found = true;
              if (!isStrokeOnly(child)) return false;
            }
          }
          return found;
        }
      }catch(_){}
      return false;
    }

    try{
      if (!item) return item;
      if (!isStrokeOnly(item)) return item;

      app.selection = null;
      item.selected = true;

      // Outline Stroke
      if (!tryMenu("outline")){
        // fallback: force fill on PathItem only
        try{
          if (item.typename === "PathItem"){
            item.filled = true;
            item.stroked = false;
          }
        }catch(_){}
        return item;
      }

      // Illustrator replaces selection with outlined result(s)
      var sel = doc.selection;
      if (sel && sel.length){
        // If multiple results, group them so downstream pathfinder works
        var out = sel[0];
        if (sel.length > 1){
          var g = tempLayer.groupItems.add();
          for (var k=0;k<sel.length;k++){
            try { sel[k].move(g, ElementPlacement.PLACEATEND); } catch(_){}
          }
          out = g;
        } else {
          try { out.move(tempLayer, ElementPlacement.PLACEATEND); } catch(_){}
        }
        return out;
      }
    }catch(_){}
    return item;
  }

  function normalizeAsCutStroke(it, strokeColor){
    try{
      if (it.typename === "PathItem"){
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
    if (inCompletedSide(container)) return;
    var items = null;
    try { items = container.pageItems; } catch(_){ items = null; }
    if (!items) return;
    for (var i=0;i<items.length;i++){
      var it = items[i];
      if (!it || inCompletedSide(it)) continue;
      var t = "";
      try { t = it.typename; } catch(_){ continue; }
      if (t === "GroupItem") collectPaths(it, arr);
      else if (t === "PathItem" || t === "CompoundPathItem") arr.push(it);
    }
  }

  function findMasterCut(){
    // Largest cut-like object in document (prefer CutContour spot if present)
    var spot = null;
    try { spot = doc.spots.getByName(CUT_SPOT_NAME); } catch(_){ spot = null; }

    var best = null;
    var bestArea = 0;
    var all = [];
    collectPaths(doc, all);

    for (var i=0;i<all.length;i++){
      var it = all[i];
      if (!it) continue;

      var ok = false;
      try{
        if (spot){
          if (it.typename === "PathItem"){
            if (it.stroked && it.strokeColor && it.strokeColor.typename === "SpotColor" && it.strokeColor.spot === spot) ok = true;
            if (it.filled  && it.fillColor   && it.fillColor.typename   === "SpotColor" && it.fillColor.spot   === spot) ok = true;
          } else if (it.typename === "CompoundPathItem"){
            for (var p=0;p<it.pathItems.length;p++){
              var pi = it.pathItems[p];
              if (!pi) continue;
              if (pi.stroked && pi.strokeColor && pi.strokeColor.typename === "SpotColor" && pi.strokeColor.spot === spot) ok = true;
              if (pi.filled  && pi.fillColor   && pi.fillColor.typename   === "SpotColor" && pi.fillColor.spot   === spot) ok = true;
            }
          }
        } else {
          ok = true;
        }
      }catch(_){ ok = false; }

      if (!ok) continue;

      var b = getItemBounds(it);
      if (!b) continue;
      var a = areaFromBounds(b);
      if (a > bestArea){
        bestArea = a;
        best = it;
      }
    }
    return best;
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


  
  function colorIsCutContourPathItem(pi){
    // Returns true if this path item uses CutContour spot on stroke or fill
    try{
      var sp = null;
      try { sp = doc.spots.getByName(CUT_SPOT_NAME); } catch(_){ sp = null; }
      if (!sp) return false;
      if (pi.stroked && pi.strokeColor && pi.strokeColor.typename === "SpotColor" && pi.strokeColor.spot === sp) return true;
      if (pi.filled  && pi.fillColor   && pi.fillColor.typename   === "SpotColor" && pi.fillColor.spot   === sp) return true;
    }catch(_){}
    return false;
  }

  function colorLooksMagenta(color){
    if (!color) return false;
    try{
      if (color.typename === "CMYKColor"){
        return (color.magenta >= 70 && color.cyan <= 25 && color.yellow <= 25);
      }
      if (color.typename === "RGBColor"){
        return (color.red >= 200 && color.blue >= 120 && color.green <= 140);
      }
    }catch(_){}
    return false;
  }

  function pathLooksCut(pi){
    if (!pi) return false;
    try { if (pi.clipping) return false; } catch(_){}
    // Prefer CutContour spot if present, else magenta heuristic
    try{
      var sp = null;
      try { sp = doc.spots.getByName(CUT_SPOT_NAME); } catch(_){ sp = null; }
      if (sp){
        return colorIsCutContourPathItem(pi);
      } else {
        if (pi.stroked && colorLooksMagenta(pi.strokeColor)) return true;
        if (pi.filled  && colorLooksMagenta(pi.fillColor)) return true;
      }
    }catch(_){}
    return false;
  }

  function robustRemove(it){
    if (!it) return false;
    try { unlockChain(it); } catch(_){}
    try { it.remove(); return true; } catch(_){}
    try{
      app.selection = null;
      it.selected = true;
      app.executeMenuCommand("clear");
      return true;
    }catch(_){}
    return false;
  }


  function deleteFilledJunk(container){
    // After Pathfinder, Illustrator often leaves filled shapes behind.
    // Delete any filled paths that are NOT cut-colored, so you don't have to "select all fills and delete".
    var arr = [];
    collectPaths(container, arr);
    for (var i=arr.length-1; i>=0; i--){
      var it = arr[i];
      if (!it) continue;
      try{
        // keep CutContour (or magenta heuristic) items; delete other filled debris
        if (it.filled && !pathLooksCut(it)){
          robustRemove(it);
        }
      }catch(_){}
    }
  }

  function cleanupPanelCutCopies(panels){
    // Deletes cut-like paths/compound paths inside Panel_* layers.
    // Safe assumption: artwork should NOT be tagged as CutContour.
    var deleted = 0;

    function collectCutItems(container, arr){
      var items = null;
      try { items = container.pageItems; } catch(_){ items = null; }
      if (!items) return;
      for (var i=0;i<items.length;i++){
        var it = items[i];
        if (!it) continue;
        var t=""; try { t = it.typename; } catch(_){ continue; }
        if (t === "GroupItem"){
          collectCutItems(it, arr);
        } else if (t === "CompoundPathItem"){
          // if any child looks like cut, delete the whole compound
          var ok = false;
          try{
            for (var j=0;j<it.pathItems.length;j++){
              if (pathLooksCut(it.pathItems[j])) { ok = true; break; }
            }
          }catch(_){}
          if (ok) arr.push(it);
        } else if (t === "PathItem"){
          if (pathLooksCut(it)) arr.push(it);
        }
      }
    }

    for (var p=0;p<panels.length;p++){
      var arr = [];
      collectCutItems(panels[p], arr);
      for (var k=arr.length-1;k>=0;k--){
        try { if (robustRemove(arr[k])) deleted++; } catch(_){}
      }
    }
    return deleted;
  }



  function deleteAllCutLikeOutsideOutLayer(outLayerName, masterLayerName){
    // Removes any cut-like paths/compounds anywhere in the doc EXCEPT those whose layer is outLayerName (and optional masterLayerName).
    // This nukes "master" leftovers even when master detection grabbed only one object or when it's grouped/compound.
    var removed = 0;
    var items = [];
    collectPaths(doc, items);

    for (var i=items.length-1;i>=0;i--){
      var it = items[i];
      if (!it) continue;      // skip anything already in output cut layer OR preserved master layer
      try{
        var lyr = it.layer;
        if (lyr && (lyr.name === outLayerName || (masterLayerName && lyr.name === masterLayerName))) continue;
      }catch(_){}
      // decide if this is cut-like (PathItem or CompoundPathItem)
      if (it.typename === "PathItem"){
        if (pathLooksCut(it)){
          try { if (robustRemove(it)) removed++; } catch(_){}
        }
      } else if (it.typename === "CompoundPathItem"){
        var ok = false;
        try{
          for (var j=0;j<it.pathItems.length;j++){
            if (pathLooksCut(it.pathItems[j])) { ok = true; break; }
          }
        }catch(_){}
        if (ok){
          try { if (robustRemove(it)) removed++; } catch(_){}
        }
      }
    }
    return removed;
  }


  // Read actual closed CutContour geometry from each panel's own copy.
  // No document-wide master search; no outlining a closed stroke into a ring.
  function isCutColor(c){
    try { return c.typename === "SpotColor" && /^cut[ _-]*contour$/i.test(c.spot.name); } catch(e){return false;}
  }
  function isContour(p){
    return !p.clipping && ((p.stroked && isCutColor(p.strokeColor)) || (p.filled && isCutColor(p.fillColor)));
  }
  function chosenTag(it){var tag=$.global.__panelContourTag;return !!tag && (it.name||"").indexOf(tag)===0;}
  function contourItems(container, out){
    var items=container.pageItems;
    for(var j=0;j<items.length;j++){
      var it=items[j]; if(it.parent !== container) continue;
      if(it.typename === "GroupItem") contourItems(it,out);
      else if(it.typename === "PathItem" && chosenTag(it)) out.push(it);
      else if(it.typename === "CompoundPathItem"){
        if(chosenTag(it)) out.push(it);
      }
    }
    if(container.typename === "Layer") for(var l=0;l<container.layers.length;l++) contourItems(container.layers[l],out);
  }
  function pathsOf(it){
    if(it.typename === "PathItem") return [it];
    var a=[]; if(it.typename === "CompoundPathItem") for(var j=0;j<it.pathItems.length;j++) a.push(it.pathItems[j]);
    return a;
  }
  function setFill(it,color){
    var a=pathsOf(it);
    for(var j=0;j<a.length;j++){
      if(!a[j].closed) throw new Error("Open CutContour path found. Close the master contour before paneling.");
      a[j].clipping=false; a[j].filled=true; a[j].fillColor=color; a[j].stroked=false;
    }
  }
  function collectResults(it,out){
    if(it.typename === "GroupItem"){
      if(it.clipped) throw new Error("Pathfinder returned a clipping group instead of cut geometry.");
      var kids=[]; for(var j=0;j<it.pageItems.length;j++) if(it.pageItems[j].parent===it) kids.push(it.pageItems[j]);
      for(var k=0;k<kids.length;k++) collectResults(kids[k],out);
    } else if(it.typename === "PathItem" || it.typename === "CompoundPathItem") out.push(it);
  }
  function inside(b,p,t){return b[0]>=p[0]-t && b[1]<=p[1]+t && b[2]<=p[2]+t && b[3]>=p[3]-t;}
  function intersects(b,p){return b[0]<p[2] && b[2]>p[0] && b[3]<p[1] && b[1]>p[3];}
  function clearTemp(layer){app.selection=null;for(var j=layer.pageItems.length-1;j>=0;j--) try{layer.pageItems[j].remove();}catch(e){}}
  var panels=findPanelLayers(); if(!panels.length) throw new Error("No panel layers found.");
  var jobs=[], total=0;
  for(var i=0;i<panels.length;i++){
    var clip=findPanelClipPath(panels[i]), contours=[];
    if(!clip) throw new Error("Missing panel clipping path: "+panels[i].name);
    contourItems(panels[i],contours);
    if(!contours.length) throw new Error("No chosen contour copy in "+panels[i].name+". Select the artwork AND its actual CutContour path before paneling.");
    for(var j=0;j<contours.length;j++){
      var pp=pathsOf(contours[j]);for(var k=0;k<pp.length;k++) if(!pp[k].closed) throw new Error("Open CutContour in "+panels[i].name);
    }
    jobs.push({layer:panels[i],bounds:clip.geometricBounds.slice(0),contours:contours});
  }
  var outLayer=getOrMakeLayer(OUT_LAYER_NAME), tempLayer=getOrMakeLayer(TEMP_LAYER_NAME);
  var originals=$.global.__panelChosenOriginals || [];
  var created=[], masterCopies=[];
  function saveMasterCopies(){
    if(!originals.length)return;
    var layer=getOrMakeLayerAtBottom(MASTER_LAYER_NAME);
    for(var i=0;i<originals.length;i++){
      masterCopies.push(originals[i].duplicate(layer,ElementPlacement.PLACEATEND));
    }
  }
  try{
    for(var i=0;i<jobs.length;i++){
      var job=jobs[i];
      for(var j=0;j<job.contours.length;j++){
        var original=job.contours[j], b=original.geometricBounds;
        if(!intersects(b,job.bounds)) continue;
        var c=getCutStrokeColor();
        clearTemp(tempLayer);
        var dup=original.duplicate(tempLayer,ElementPlacement.PLACEATEND);unlockChain(dup);setFill(dup,c);
        var results=[];
        if(inside(b,job.bounds,0.01)) results=[dup];
        else {
          var rect=makeRectFromBounds(job.bounds,tempLayer);rect.filled=true;rect.fillColor=c;rect.stroked=false;
          var g=tempLayer.groupItems.add();rect.move(g,ElementPlacement.PLACEATEND);dup.move(g,ElementPlacement.PLACEATEND);
          var raw=doIntersectGetResults(g);
          for(var k=0;k<raw.length;k++) collectResults(raw[k],results);
        }
        for(var k=0;k<results.length;k++){
          var it=results[k], ps=pathsOf(it); if(!ps.length) continue;
          var valid=true;for(var q=0;q<ps.length;q++) if(ps[q].clipping || !ps[q].closed) valid=false;
          if(!valid || !inside(it.geometricBounds,job.bounds,0.1)) throw new Error("Invalid Pathfinder geometry in "+job.layer.name);
          it.move(outLayer,ElementPlacement.PLACEATEND);normalizeAsCutStroke(it,c);it.name="__PANEL_CUT__"+job.layer.name;created.push(it);total++;
        }
      }
    }
    if(!total) throw new Error("No cut geometry generated. Original contours preserved.");
    try{saveMasterCopies();}
    catch(error){throw new Error("Could not copy the selected master contour: "+error);}
  }catch(e){
    for(var z=masterCopies.length-1;z>=0;z--)try{masterCopies[z].remove();}catch(_){}
    for(var z=created.length-1;z>=0;z--) try{created[z].remove();}catch(_){}
    clearTemp(tempLayer);try{tempLayer.remove();}catch(_){};throw e;
  }
  clearTemp(tempLayer);try{tempLayer.remove();}catch(_){}
  for(var i=0;i<jobs.length;i++)for(var j=jobs[i].contours.length-1;j>=0;j--) robustRemove(jobs[i].contours[j]);
  app.selection=null;
  alert("Generated actual CutContour intersections\nPanels: "+jobs.length+"\nCut pieces: "+total+"\nMaster copies saved: "+masterCopies.length);
})();
