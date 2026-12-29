/* 
  Extend Panel Clips + (optional) Make Artboard at Selection Bounds — deduped traversal
  - Based on helper_bleed.js (extend Panel_*_CLIPPED masks by bleed at 1:X scale)
  - NEW: checkbox to create a new artboard sized to the current selection's bounds,
         with optional padding in inches (also converted by 1:X scale).

  Notes:
    • Artboard rect uses Illustrator's [left, top, right, bottom] in points.
    • Padding enters as real-world inches, converted by "1 : X" scale.
*/

(function () {
  if (!app.documents.length) { alert("Open a document first."); return; }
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
  if (!(bleedIn >= 0) || !(scaleX > 0)) { alert("Enter positive numbers for Bleed and Scale."); return; }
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
    if (!container || inCompletedSide(container)) return;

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
          if (!gi || inCompletedSide(gi) || _alreadySeen(gi)) continue;
          cb(gi);
          walk(gi, cb);
        }
      }
    }catch(_){}
  }
  function findClipObjectInGroup(g){
    for(var i=0;i<g.pathItems.length;i++){var it=g.pathItems[i];if(it.parent===g && it.clipping && it.name==="__PP_OUTER_PANEL_MASK__")return it;}return null;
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

  var currentPanels=$.global.__panelBleedTargets;
  var targets=[];
  if(currentPanels && currentPanels.doc===doc) targets=currentPanels.groups;
  else walk(doc,function(node){if(isPanelClippedGroup(node)) targets.push(node);});
  for(var i=0;i<targets.length;i++){
    var node=targets[i];
    panelsSeen++;
    var mask=findClipObjectInGroup(node);
    if(!mask){panelsSkipped++;continue;}
    if(offsetPt>0){
      var b=mask.geometricBounds;
      var left=b[0]-offsetPt, top=b[1]+offsetPt, right=b[2]+offsetPt, bottom=b[3]-offsetPt;
      // Only the generated rectangular panel mask changes; all artwork stays in its group.
      mask.setEntirePath([[left,top],[right,top],[right,bottom],[left,bottom]]);
      mask.closed=true;
    }
    panelsUpdated++;
  }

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
})();