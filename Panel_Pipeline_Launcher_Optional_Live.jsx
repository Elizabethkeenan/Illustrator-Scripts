#target illustrator
#targetengine "PanelinatorOptionalLive"
/*
  Panel Pipeline Launcher (LA-Scripts-safe)

  Key fix:
    - When this launcher is run via a toolbar/dispatcher (like LA Scripts),
      $.fileName may point to the *dispatcher* or be empty.
    - This version finds the real folder by:
        1) $.fileName (normal)
        2) parsing $.stack for a .jsx path (common when eval'd)
        3) using a saved folder preference (userData)
        4) prompting once via Folder.selectDialog

  Expected modules (can be in the same folder you select):
    - Paneler_CLEAN_ORIENT_v4_4_no_overlap_option.jsx
    - Generate_PaneledCutStrokes_FromMaster_ByClip_v5_keepOneMasterAtBottom.jsx
    - Bundle_Panels_WithCuts_v7_boundsTolerance.jsx
    - helper_bleed_makeArtboard_v2_singlePass.jsx
*/

(function () {
  if (app.documents.length === 0) { alert("Open a document first."); return; }

function stage(msg){
    try{var f=new File(Folder.desktop.fsName+"/Panelinator-Manual.txt");
    if(f.open("a")){f.writeln(new Date().toString()+"  "+msg);f.close();}}catch(ignore){}
  }
  stage("Launcher started");
  var existing=$.global.__panelInspectRun;
  if(existing){
    if(existing.resume)existing.resume();
    return;
  }

  var doc = app.activeDocument;
  function isPreviewLayer(layer){
    return layer.printable===false && /^__PANEL_PREVIEW__(?:\d+_\d+)?$/.test(layer.name);
  }

  function clearAbandonedOverlays(){
    var removed=0;
    for(var i=doc.layers.length-1;i>=0;i--){
      var layer=doc.layers[i];
      if(!isPreviewLayer(layer))continue;
      layer.locked=false;
      layer.remove();
      removed++;
    }
    return removed;
  }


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

  var PREF_FILE_NAME = "PanelPipelineOptionalLive.pref.txt";

  function readPrefFolder(){
    try{
      var f = new File(Folder.userData.fsName + "/" + PREF_FILE_NAME);
      if (!f.exists) return null;
      f.open("r");
      var p = (f.read() || "").replace(/^\s+|\s+$/g,"");
      f.close();
      if (!p) return null;
      var dir = new Folder(p);
      return dir.exists ? dir : null;
    }catch(_){}
    return null;
  }

  function writePrefFolder(folderObj){
    try{
      var f = new File(Folder.userData.fsName + "/" + PREF_FILE_NAME);
      f.open("w");
      f.write(folderObj.fsName);
      f.close();
      return true;
    }catch(_){}
    return false;
  }

  function folderFromFileName(){
    try{
      if ($.fileName){
        var f = new File($.fileName);
        if (f.exists) return f.parent;
      }
    }catch(_){}
    return null;
  }

  function folderFromStack(){
    try{
      var st = $.stack;
      if (!st) return null;

      // Look for a Windows path ending in .jsx or .jsxbin in the stack text.
      var m = st.match(/([A-Za-z]:[^\n\r]*?\.(?:jsxbin|jsx))/i);
      if (m && m[1]){
        var f = new File(m[1]);
        if (f.exists) return f.parent;
      }
    }catch(_){}
    return null;
  }

  function isPipelineFolder(dir){
    return dir && new File(dir.fsName + "/Panel_Pipeline_Launcher_Optional_Live.jsx").exists &&
      new File(dir.fsName + "/Paneler_CLEAN_ORIENT_v4_4_no_overlap_option.jsx").exists;
  }

  function resolveBaseFolder(){
    var candidates=[folderFromFileName(),folderFromStack(),readPrefFolder()];
    for(var i=0;i<candidates.length;i++) if(isPipelineFolder(candidates[i])) return candidates[i];
    var dir=Folder.selectDialog("Select the extracted Complex Clip Preview pipeline folder");
    if(!dir) return null;
    if(!isPipelineFolder(dir)){alert("Choose the folder containing the Complex Clip Preview launcher and its companion scripts.");return null;}
    writePrefFolder(dir);
    return dir;
  }

  function evalInFolder(dir, filename){
    var f = new File(dir.fsName + "/" + filename);
    if (!f.exists){
      alert("Missing script:\n\n" + filename + "\n\nLooked in:\n" + dir.fsName + "\n\nIf you moved files, re-run and select the correct folder when prompted.");
      return false;
    }
    try{
      $.evalFile(f);
      return true;
    }catch(e){
      alert("Error running:\n" + filename + "\n\n" + e);
      return false;
    }
  }

  // ---------------- UI ----------------
  var dlg = new Window("dialog", "Panel Pipeline Launcher - Optional Live");
  dlg.orientation = "column";
  dlg.alignChildren = "fill";
  dlg.margins = 12;

  var p = dlg.add("panel", undefined, "Steps");
  p.orientation = "column";
  p.alignChildren = "left";
  p.margins = 10;

  var cb1 = p.add("checkbox", undefined, "1) Paneler (create Panel_* layers)"); cb1.value = true;
  var cb2 = p.add("checkbox", undefined, "2) Generate per-panel cuts from master (keeps one __MASTER_CUT__)"); cb2.value = true;
  var cb3 = p.add("checkbox", undefined, "3) Bundle panels + cuts into __PANELS_BUNDLED__"); cb3.value = true;
  var cb4 = p.add("checkbox", undefined, "4) Extend panel clips for seam bleed (+ optional artboard)"); cb4.value = true;

  var p2 = dlg.add("panel", undefined, "Run options");
  p2.orientation = "column";
  p2.alignChildren = "left";
  p2.margins = 10;

  var cbStop = p2.add("checkbox", undefined, "Stop on error (recommended)"); cbStop.value = true;
  p2.add("statictext",undefined,"Enable Live Preview in the panel size dialog.");

  var actions=dlg.add("group");
  actions.orientation="row";
  actions.alignChildren=["fill","top"];

  var panelActions=actions.add("group");
  panelActions.orientation="column";
  panelActions.alignChildren="fill";
  panelActions.add("button",undefined,"Run",{name:"ok"});
  var repanelButton=panelActions.add("button",undefined,"Repanel Side");
  repanelButton.onClick=function(){dlg.close(6);};
  var templateButton=panelActions.add("button",undefined,"Rasterize Template");
  templateButton.onClick=function(){dlg.close(2);};

  var layerActions=actions.add("group");
  layerActions.orientation="column";
  layerActions.alignChildren="fill";
  var clearButton=layerActions.add("button",undefined,"Clear Preview Boxes");
  clearButton.onClick=function(){dlg.close(3);};
  var repairButton=layerActions.add("button",undefined,"Consolidate Side Layer");
  repairButton.onClick=function(){dlg.close(4);};
  var finishButton=layerActions.add("button",undefined,"Finish Side Archive");
  finishButton.onClick=function(){dlg.close(5);};

  var cancel=dlg.add("button",undefined,"Cancel",{name:"cancel"});
  cancel.alignment="right";

  stage("Launcher dialog");var task=dlg.show();stage("Launcher action "+task);
  if(task===2){rasterizeTemplate();return;}
  if(task===3){
    try{clearAbandonedOverlays();}
    catch(e){alert("Could not clear preview boxes: "+e);}
    return;
  }
  if(task===4){repairSideMasters();return;}
  if(task===5){finishInterruptedArchive();return;}
  var repanelSource=null;
  if(task===6){
    repanelSource=findRepanelSource(doc.activeLayer);
    if(!repanelSource){
      alert("Select a finished SIDE layer with a saved Master Art + Cut group.");
      return;
    }
  }else if(task!==1)return;

  var baseDir = resolveBaseFolder();
  if (!baseDir){
    alert("No script folder selected; cancelled.");
    return;
  }

  $.global.__panelSourceItems = [];
  $.global.__panelGenerated=false;
  $.global.__panelBleedTargets = null;
  function outputLayers(){
    var result = [];
    for (var j=0;j<doc.layers.length;j++){
      var l=doc.layers[j];
      if (/^panel[\s_\-]*\d+$/i.test(l.name) || /^__(PANELS_BUNDLED|MASTER_ART|MASTER_CUT|CUT|CUT_MASTER)__$/.test(l.name)) result.push(l);
    }
    return result;
  }
  function hasLayer(name){
    for (var j=0;j<doc.layers.length;j++) if (doc.layers[j].name === name) return true;
    return false;
  }
  function moveOutputIntoSide(layer,container){
    var name=layer.name, locked=layer.locked, visible=layer.visible, printable=layer.printable;
    var destination=null, copied=false;
    try{
      layer.locked=false;
      layer.visible=true;
      doc.activeLayer=container;
      try{layer.move(container,ElementPlacement.PLACEATBEGINNING);}
      catch(moveError){
        if(layer.parent===container)return;
        if(layer.layers.length)throw moveError;
        // Generated output layers are flat. Rebuild the layer if Illustrator refuses to move it.
        destination=container.layers.add();
        destination.name=name;
        destination.printable=printable;
        doc.activeLayer=destination;
        for(var j=0;j<layer.pageItems.length;j++){
          var item=layer.pageItems[j];
          if(item.parent!==layer)continue;
          var itemLocked=item.locked;
          try{
            item.locked=false;
            var copy=item.duplicate(destination,ElementPlacement.PLACEATEND);
            copy.locked=itemLocked;
          }finally{item.locked=itemLocked;}
        }
        copied=true;
        doc.activeLayer=container;
        layer.remove();
      }
    }catch(error){
      if(destination && !copied){
        try{doc.activeLayer=container;destination.remove();}catch(_){}
      }
      throw new Error("Moving "+name+" into "+container.name+": "+error);
    }finally{
      var survivingLayer=copied ? destination : layer;
      try{survivingLayer.visible=visible;survivingLayer.locked=locked;}catch(_){}
      if(copied)try{layer.visible=visible;layer.locked=locked;}catch(_){}
    }
  }

  function archive(layers, side){
    if(!layers.length)return;
    var base="SIDE - "+side, name=base, n=2;
    while(hasLayer(name))name=base+" ("+(n++)+")";
    doc.selection=null;
    var container=doc.layers.add();
    container.name=name;
    container.locked=false;
    container.visible=true;
    doc.activeLayer=container;
    for(var j=layers.length-1;j>=0;j--)moveOutputIntoSide(layers[j],container);
    return container;
  }

  function finishInterruptedArchive(){
    var side=doc.activeLayer;
    while(side && side.typename==="Layer" && !/^SIDE - /i.test(side.name))side=side.parent;
    if(!side || side.typename!=="Layer"){
      alert("Select the partially saved SIDE layer in Illustrator first.");
      return;
    }
    var names={}, pending=[];
    for(var i=0;i<side.layers.length;i++)names[side.layers[i].name]=true;
    var splitMaster=Boolean(names.__MASTER_ART__)!==Boolean(names.__MASTER_CUT__);
    for(var i=0;i<doc.layers.length;i++){
      var layer=doc.layers[i];
      if(/^__(PANELS_BUNDLED|MASTER_ART|MASTER_CUT|CUT|CUT_MASTER)__$/.test(layer.name) && !names[layer.name]){
        pending.push(layer);
        names[layer.name]=true;
      }
    }
    if(!splitMaster || !names.__MASTER_ART__ || !names.__MASTER_CUT__ || !pending.length){
      alert("Select the interrupted side with its master art and cut split across the side and working layers.");
      return;
    }
    var locked=side.locked, visible=side.visible;
    try{
      doc.selection=null;
      side.locked=false;
      side.visible=true;
      for(var j=pending.length-1;j>=0;j--)moveOutputIntoSide(pending[j],side);
      consolidateSide(side);
      alert("Finished saving "+side.name+".");
    }catch(error){alert(error.message || String(error));}
    finally{side.visible=visible;side.locked=locked;}
  }
  function findSideMasters(container){
    var art=null, cut=null;
    for(var i=0;i<container.layers.length;i++){
      var layer=container.layers[i];
      if(layer.name==="__MASTER_ART__")art=layer;
      if(layer.name==="__MASTER_CUT__")cut=layer;
    }
    return art && cut && art.pageItems.length && cut.pageItems.length ? {art:art,cut:cut} : null;
  }

  function sideMasterNames(side){
    var label=side.name.replace(/^SIDE - /i,"");
    return "MASTER - "+label;
  }

  function findLegacyMaster(side){
    for(var i=0;i<side.layers.length;i++){
      var layer=side.layers[i];
      if(layer.name!=="__MASTER__" && layer.name!==sideMasterNames(side))continue;
      for(var j=0;j<layer.groupItems.length;j++){
        var group=layer.groupItems[j];
        if(group.parent===layer && /^Master Art \+ Cut(?: - |$)/.test(group.name))return {layer:layer,group:group};
      }
    }
    return null;
  }

  function repairSideMasters(){
    var side=doc.activeLayer;
    while(side && side.typename==="Layer" && !/^SIDE - /i.test(side.name))side=side.parent;
    if(!side || side.typename!=="Layer"){
      alert("Select the SIDE layer you want to consolidate first.");
      return;
    }
    try{
      consolidateSide(side);
      alert("Saved panels and masters together in "+side.name+".");
    }catch(error){alert(error.message || String(error));}
  }

  function consolidateSide(side){
    var sources=[], printLayers=[], artLayers=[], cutLayers=[], copied=[], unlocked=[];
    var previous={}, master=null, staged=false, activeLocked=side.locked, activeVisible=side.visible;
    var legacy=findLegacyMaster(side), masterName=sideMasterNames(side);
    for(var i=0;i<side.layers.length;i++){
      var layer=side.layers[i];
      if(legacy && layer===legacy.layer)continue;
      if(layer.name==="__MASTER_ART__")artLayers.push(layer);
      else if(layer.name==="__MASTER_CUT__" || layer.name==="__CUT_MASTER__")cutLayers.push(layer);
      else if(/^Panel[\s_\-]*\d+$/i.test(layer.name) || /^__(PANELS_BUNDLED|CUT)__$/.test(layer.name))printLayers.push(layer);
    }
    for(var i=0;i<doc.layers.length;i++){
      var layer=doc.layers[i];
      if(layer.name===masterName)artLayers.push(layer);
    }

    function unlock(item){
      if(item.locked){unlocked.push(item);item.locked=false;}
      if(item.typename==="GroupItem"){
        for(var i=0;i<item.pageItems.length;i++){
          var child=item.pageItems[i];
          if(child.parent===item)unlock(child);
        }
      }
    }

    function copyLayer(layer,parent,destination,markCut,keepVisibility){
      if(layer.layers.length)throw new Error("Cannot consolidate a layer with sublayers: "+layer.name);
      var index=sources.length;
      sources.push(layer);
      previous[index]=layer.visible;
      unlock(layer);
      layer.visible=true;
      if(parent!==layer)unlock(parent);
      for(var j=0;j<parent.pageItems.length;j++){
        var item=parent.pageItems[j];
        if(item.parent!==parent)continue;
        unlock(item);
        var copy=item.duplicate(destination,ElementPlacement.PLACEATEND);
        if(destination===side)copied.push(copy);
        if(markCut)copy.name="__MASTER_CUT_ITEM__"+(item.name||"CutContour");
        if(keepVisibility && !previous[index])copy.hidden=true;
      }
    }

    try{
      side.locked=false;
      side.visible=true;
      doc.selection=null;
      doc.activeLayer=side;
      for(var i=0;i<printLayers.length;i++)copyLayer(printLayers[i],printLayers[i],side,false,true);
      if(legacy || artLayers.length || cutLayers.length){
        master=side.groupItems.add();
        copied.push(master);
        master.name="Master Art + Cut - "+side.name.replace(/^SIDE - /i,"");
        for(var i=0;i<cutLayers.length;i++)copyLayer(cutLayers[i],cutLayers[i],master,true,false);
        if(legacy)copyLayer(legacy.layer,legacy.group,master,false,false);
        for(var i=0;i<artLayers.length;i++)copyLayer(artLayers[i],artLayers[i],master,false,false);
        master.hidden=true;
      }
      staged=true;
      for(var i=sources.length-1;i>=0;i--)sources[i].remove();
    }catch(error){
      if(!staged)for(var i=copied.length-1;i>=0;i--)try{copied[i].remove();}catch(_){}
      throw new Error("Consolidating "+side.name+": "+error);
    }finally{
      for(var i=0;i<sources.length;i++)try{sources[i].visible=previous[i];}catch(_){}
      for(var j=unlocked.length-1;j>=0;j--)try{unlocked[j].locked=true;}catch(_){}
      side.visible=activeVisible;
      side.locked=activeLocked;
    }
  }

  function findRepanelSource(layer){
    while(layer && layer.typename==="Layer" && !/^SIDE - /i.test(layer.name))layer=layer.parent;
    if(!layer || layer.typename!=="Layer")return null;
    var label=layer.name.replace(/^SIDE - /i,"").replace(/ \(\d+\)$/,"");
    for(var i=0;i<layer.groupItems.length;i++){
      var group=layer.groupItems[i];
      if(group.parent===layer && /^Master Art \+ Cut(?: - |$)/.test(group.name)){
        return {layer:layer,group:group,label:label};
      }
    }
    return null;
  }

  function revealRepanelSource(source){
    var layer=source.layer, group=source.group;
    var layerLocked=layer.locked, layerVisible=layer.visible, hidden=group.hidden, locked=group.locked;
    function restore(){
      try{group.hidden=hidden;group.locked=locked;}catch(_){}
      try{layer.visible=layerVisible;layer.locked=layerLocked;}catch(_){}
    }
    try{
      layer.locked=false;
      layer.visible=true;
      group.locked=false;
      group.hidden=false;
    }catch(error){restore();throw error;}
    return restore;
  }

  function askSide(initialLabel){
    var w=new Window("dialog", "Which side are you paneling?");
    w.orientation="column"; w.alignChildren="fill";
    w.add("statictext",undefined,"Choose where the completed panels will go:");
    var dd=w.add("dropdownlist",undefined,["Driver Side","Passenger Side","Front","Rear","Roof","Custom"]); dd.selection=0;
    var custom=w.add("edittext",undefined,""); custom.characters=30; custom.enabled=false;
    dd.onChange=function(){custom.enabled=dd.selection.index===5;};
    if(initialLabel){
      var matched=false;
      for(var i=0;i<5;i++){
        if(dd.items[i].text===initialLabel){dd.selection=i;matched=true;break;}
      }
      if(!matched){dd.selection=5;custom.enabled=true;custom.text=initialLabel;}
    }
    var row=w.add("group"); row.alignment="right";
    var ok=row.add("button",undefined,"Save side",{name:"ok"});
    row.add("button",undefined,"Cancel",{name:"cancel"});
    ok.onClick=function(){if(dd.selection.index===5 && !custom.text.replace(/^\s+|\s+$/g,"")){alert("Enter a side name.");return;}w.close(1);};
    if(w.show()!==1) return null;
    return dd.selection.index===5 ? custom.text.replace(/^\s+|\s+$/g,"") : dd.selection.text;
  }
  stage("Side selection");var side=(repanelSource || cb3.value) ? askSide(repanelSource ? repanelSource.label : null) : null;
  if((repanelSource || cb3.value) && side===null)return;

  // Migrate old loose output only when starting a fresh paneling run.
  // Preserve the original pipeline's top-level working layer names.
  if (cb1.value || repanelSource){
    var old=outputLayers();
    if(old.length){
      if(!confirm("Existing panel/cut layers were found. Move them into SIDE - Previous Output before starting a new side?")) return;
      var sourceSelection=[], selected=doc.selection;
      if(selected && selected.length) for(var j=0;j<selected.length;j++)sourceSelection.push(selected[j]);
      try{
        archive(old,"Previous Output");
        if(sourceSelection.length)doc.selection=sourceSelection;
      }catch(e){alert("Could not prepare previous output: "+e);return;}
    }
  }

  // ---------------- Execute ----------------
  var steps = [
    { on: !!repanelSource || cb1.value, name: "Paneler_CLEAN_ORIENT_v4_4_no_overlap_option.jsx" },
    { on: !!repanelSource || cb2.value, name: "Generate_PaneledCutStrokes_FromMaster_ByClip_v5_keepOneMasterAtBottom.jsx" },
    { on: !!repanelSource || cb3.value, name: "Bundle_Panels_WithCuts_v7_boundsTolerance.jsx" },
    { on: cb4.value, name: "helper_bleed_makeArtboard_v2_singlePass.jsx" }
  ];

  function finishPipeline(){
    try{
      for(var i=1;i<steps.length;i++){
        if(steps[i].on && !evalInFolder(baseDir,steps[i].name))return;
      }
    }finally{
      $.global.__panelBleedTargets=null;
    }

    if(steps[2].on && hasLayer("__PANELS_BUNDLED__")){
      var container;
      try{container=archive(outputLayers(),side);}
      catch(e){alert("Could not save side container: "+e.message);return;}
      try{consolidateSide(container);}
      catch(e){alert("Panels saved in "+container.name+". Side consolidation stopped.\n"+e.message);return;}
      alert("Pipeline complete. Saved to "+container.name);
    }else alert("Selected steps complete. Output left in working layers.");
    return true;
  }

  if(!steps[0].on){finishPipeline();return;}

  var restoreSource=null;
  try{if(repanelSource)restoreSource=revealRepanelSource(repanelSource);}
  catch(e){alert("Could not open the saved master: "+e);return;}
  function returnSavedMaster(){
    if(!restoreSource)return;
    restoreSource();
    restoreSource=null;
  }
  var session={source:repanelSource ? repanelSource.group : null,canvasPreview:false,sideLabel:side,savedOverlay:null,resume:null,cleanup:null,finish:function(){
    var complete=false;
    try{
      if($.global.__panelGenerated)complete=finishPipeline()===true;
    }finally{
      if(!complete && session.savedOverlay)try{session.savedOverlay.remove();}catch(_){}
      returnSavedMaster();
      $.global.__panelBleedTargets=null;
      if($.global.__panelInspectRun===session)$.global.__panelInspectRun=null;
    }
  }};
  $.global.__panelInspectRun=session;
  stage("Starting paneler");if(!evalInFolder(baseDir,steps[0].name) || !session.resume){
    if(session.cleanup)session.cleanup();
    returnSavedMaster();
    if($.global.__panelInspectRun===session)$.global.__panelInspectRun=null;
  }

})();
