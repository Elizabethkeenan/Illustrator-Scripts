#target illustrator
/*
  Bundle_Panels_WithCuts_v5_topLevelSafe.jsx

  Fix for "skips groups / only works if no hidden groups":
  - DO NOT iterate/move Layer.pageItems directly (it includes nested children).
  - Instead, compute the UNIQUE TOP-LEVEL items whose parent is the panel layer (or sublayer),
    and move ONLY those. This moves entire clip groups intact and prevents invalid-object skips.

  Also:
  - Collect cut items from __CUT__ as TOP-LEVEL too (so grouped cuts move correctly).
  - Still handles master/leftover cuts (not inside any panel bounds).
  - Deletes empty panel layers recursively (optional).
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


  // ---------- SETTINGS ----------
  var CUT_LAYER_NAME = "__CUT__";
  var OUT_LAYER_NAME = "__PANELS_BUNDLED__";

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
        if (inCompletedSide(lyr)) continue;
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
    for(var i=0;i<panelLayer.groupItems.length;i++){
      var g=panelLayer.groupItems[i];if(g.parent!==panelLayer || !g.clipped || g.name!==panelLayer.name+"_CLIPPED")continue;
      for(var j=0;j<g.pathItems.length;j++){var q=g.pathItems[j];if(q.parent===g && q.clipping && q.closed)return q;}
    }return null;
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

  var panels = findPanelLayers();
  if (!panels.length){ alert("No panel layers found (names like Panel_01 / Panel1)."); return; }

  // Compute panel bounds robustly (clip box if present, else visibleBounds)
  var panelBounds = [];
  for (var p=0; p<panels.length; p++){
    var lyr = panels[p];
    var box = findPanelClipBox(lyr);
    var b = null;
    if (box){ try { b = box.geometricBounds; } catch(_){ b = null; } }
    if (!b){ try { b = lyr.visibleBounds; } catch(_){ b = null; } }
    if (b) panelBounds.push({ layer: lyr, bounds: b });
  }
  if (!panelBounds.length){ alert("Couldn't compute bounds for panel layers."); return; }

  var outLayer = getOrMakeLayer(OUT_LAYER_NAME);
  outLayer.zOrder(ZOrderMethod.BRINGTOFRONT);

  // Collect cut items as top-levels
  var cuts = collectTopLevelCuts(cutLayer);

  // Pre-pass: identify leftovers (not in any panel bounds)
  var leftovers = [];
  for (var c=cuts.length-1; c>=0; c--){
    var cut = cuts[c];
    if (!cut) continue;
    if (/^__PANEL_CUT__/.test(cut.name || "")) continue;

    var cb;
    cb = getItemBounds(cut);
    if (!cb) continue;
    var pt = centerOfBounds(cb);

    var inAny = false;
    var overlaps = 0;
    var containedIn = 0;
    var tol = 12; // points tolerance (~0.167")
    for (var pb=0; pb<panelBounds.length; pb++){
      if (overlapsBounds(cb, panelBounds[pb].bounds)) overlaps++;
      if (boundsContained(cb, panelBounds[pb].bounds, tol)) { containedIn++; }
    }
    // A valid panel cut should be contained within exactly one panel.
    if (containedIn === 1) inAny = true;
    // fallback: if it overlaps exactly one panel, treat as belonging to that panel
    if (!inAny && overlaps === 1) inAny = true;

    if (!inAny){
      leftovers.push(cut);
      cuts.splice(c, 1);
    }
  }

  if (leftovers.length && LEFTOVER_CUTS_ACTION !== "keep"){
    if (LEFTOVER_CUTS_ACTION === "move"){
      var masterLayer = getOrMakeLayer(CUT_MASTER_LAYER_NAME);
      try { masterLayer.zOrder(ZOrderMethod.SENDTOBACK); } catch(_){}
      for (var lc=0; lc<leftovers.length; lc++){
        try { leftovers[lc].move(masterLayer, ElementPlacement.PLACEATEND); } catch(_){}
      }
    } else if (LEFTOVER_CUTS_ACTION === "delete"){
      for (var ld=0; ld<leftovers.length; ld++){
        try { leftovers[ld].remove(); } catch(_){}
      }
    }
  }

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
      try { art.move(g, ElementPlacement.PLACEATEND); } catch(_){}
    }

    // Move cuts whose center is inside this panel bounds
    var movedThisPanel = 0;
    for (var k=cuts.length-1; k>=0; k--){
      var cut2 = cuts[k];
      if (!cut2) continue;

      var cb2;
      cb2 = getItemBounds(cut2);
      if (!cb2) continue;
      var pt2 = centerOfBounds(cb2);

      var tol2 = 12;
      if ((/^__PANEL_CUT__/.test(cut2.name || "")) ? cut2.name === "__PANEL_CUT__"+panelLayer.name : boundsContained(cb2, b, tol2)){
        try {
          cut2.move(g, ElementPlacement.PLACEATBEGINNING); // behind art
          cuts.splice(k, 1);
          movedThisPanel++;
          bundledCuts++;
        } catch(_){}
      }
    }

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

  // Remaining cuts (rare): treat as leftovers too
  if (cuts.length && LEFTOVER_CUTS_ACTION !== "keep"){
    if (LEFTOVER_CUTS_ACTION === "move"){
      var masterLayer2 = getOrMakeLayer(CUT_MASTER_LAYER_NAME);
      for (var r=0; r<cuts.length; r++){
        try { cuts[r].move(masterLayer2, ElementPlacement.PLACEATEND); } catch(_){}
      }
    } else if (LEFTOVER_CUTS_ACTION === "delete"){
      for (var rr=0; rr<cuts.length; rr++){
        try { cuts[rr].remove(); } catch(_){}
      }
    }
  }

  // Delete empty panel layers
  if (DELETE_EMPTY_PANEL_LAYERS){
    for (var pl=0; pl<panels.length; pl++){
      try { deleteEmptyLayersRecursive(panels[pl]); } catch(_){}
      try { if (isLayerEmptyRecursive(panels[pl])) panels[pl].remove(); } catch(_){}
    }
  }

  alert("Bundled panels: " + bundledPanels +
        "\nCuts bundled: " + bundledCuts +
        "\nMaster/leftover cuts handled: " + leftovers.length +
        "\n\nBundles are in: " + OUT_LAYER_NAME);
})();
