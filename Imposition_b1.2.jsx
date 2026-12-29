#target illustrator
(function(){
var mm=72/25.4, W=210,H=297,PW=190,PH=277;
if(!app.documents.length){alert('ドキュメントを開いてください。');return;}
var d=app.activeDocument,s=d.selection;
if(!s || !s.length || s.typename==='TextRange'){alert('アートワークを選択してください。');return;}
var src=[], b=null,i;
for(i=0;i<s.length;i++){if(!s[i].geometricBounds || !s[i].duplicate){alert('オブジェクト選択で実行してください。');return;}src.push(s[i]);var q=s[i].geometricBounds;b=b?[Math.min(b[0],q[0]),Math.max(b[1],q[1]),Math.max(b[2],q[2]),Math.min(b[3],q[3])]:q.slice(0);}
var ow=(b[2]-b[0])/mm,oh=(b[1]-b[3])/mm;if(ow<=0||oh<=0){alert('幅と高さが必要です。');return;}
// The finish size is ALWAYS geometricBounds (the path, not the stroke).
function configuredColor(f){return !!f&&f.typename!=='NoColor';}
function configuredStroke(o){
 if(o.hidden||o.guides||o.clipping)return false;
 var j;
 if(o.typename==='PathItem')return !!o.stroked&&configuredColor(o.strokeColor);
 if(o.typename==='CompoundPathItem'){
  for(j=0;j<o.pathItems.length;j++)if(configuredStroke(o.pathItems[j]))return true;
 }
 if(o.typename==='GroupItem'){
  for(j=0;j<o.pageItems.length;j++)if(o.pageItems[j].parent===o&&configuredStroke(o.pageItems[j]))return true;
 }
 if(o.typename==='TextFrame'){
  try{var chars=o.textRange.characters;for(j=0;j<chars.length;j++)if(configuredColor(chars[j].characterAttributes.strokeColor))return true;}catch(ignore){}
 }
 return false;
}
var hasSelectedStroke=false;
for(i=0;i<src.length;i++)if(configuredStroke(src[i])){hasSelectedStroke=true;break;}
// Find a solid background rectangle, allowing minor bounds differences and clipping groups.
function background(item){
 if(item.hidden || item.opacity===0)return null;
 if(item.typename==='GroupItem'){for(var j=item.pageItems.length-1;j>=0;j--){var f=background(item.pageItems[j]);if(f)return f;}return null;}
 if(item.typename==='CompoundPathItem'){for(var j=0;j<item.pathItems.length;j++){var f=background(item.pathItems[j]);if(f)return f;}return null;}
 if(item.typename!=='PathItem'||!item.closed||!item.filled||item.clipping||item.guides)return null;
 var a=item.geometricBounds,tol=0.5*mm;
 if(Math.abs(a[0]-b[0])>tol||Math.abs(a[1]-b[1])>tol||Math.abs(a[2]-b[2])>tol||Math.abs(a[3]-b[3])>tol)return null;
 var area=Math.abs(item.area),boxArea=(a[2]-a[0])*(a[1]-a[3]);
 if(!boxArea||area/boxArea<0.98)return null;
 var f=item.fillColor;return /^(CMYKColor|RGBColor|GrayColor|SpotColor|LabColor)$/.test(f.typename)&&hasInk(f)?f:null;
}
var margins=[10,10,10,10], bleedSize=3, extra=[], two=false;
var prefs=new File(Folder.userData.fsName+'/TackImposition_margins.txt'), savedCommon=true, markWidth=0.25;
var markPrefs=new File(Folder.userData.fsName+'/TackImposition_markWidth.txt');
function validMark(t){return /^(?:\d+(?:\.\d+)?|\.\d+)$/.test(t)&&Number(t)>=0.01&&Number(t)<=3;}
try{if(markPrefs.exists&&markPrefs.open('r')){var mt=markPrefs.read();markPrefs.close();if(validMark(mt))markWidth=Number(mt);}}catch(ignore){}

try{if(prefs.exists&&prefs.open('r')){var pv=prefs.read().split(',');prefs.close();if(/^[01]$/.test(pv[0])&&pv.length===5){var good=true;for(var pi=1;pi<5;pi++)if(!/^(?:[0-9]|1[0-5])$/.test(pv[pi]))good=false;if(good){savedCommon=pv[0]==='1';for(pi=0;pi<4;pi++)margins[pi]=Number(pv[pi+1]);if(savedCommon)for(pi=1;pi<4;pi++)margins[pi]=margins[0];}}}}catch(ignore){}

function intersects(a,z){return a[0]<z[2]&&a[2]>z[0]&&a[1]>z[3]&&a[3]<z[1];}
function selectedAncestor(o){while(o&&o.typename!=='Document'){for(var j=0;j<src.length;j++)if(o===src[j])return true;o=o.parent;}return false;}
function orderedCandidates(candidates){
 var result=[];
 for(var j=0;j<d.pageItems.length;j++){
  var o=d.pageItems[j],found=false,covered=false;
  for(var k=0;k<candidates.length;k++)if(o===candidates[k]){found=true;break;}
  if(!found)continue;
  var parent=o.parent;
  while(parent&&parent.typename!=='Document'&&parent.typename!=='Layer'){
   for(k=0;k<candidates.length;k++)if(parent===candidates[k]){covered=true;break;}
   if(covered)break;parent=parent.parent;
  }
  if(!covered)result.push(o);
 }
 return result;
}
function usable(o){while(o&&o.typename!=='Document'){if(o.hidden||o.locked||o.visible===false)return false;o=o.parent;}return true;}
// White is transparent for bleed detection ONLY; the original colors are never modified.
function isWhite(f){
 if(!f)return false;
 switch(f.typename){
 case 'CMYKColor':return f.cyan===0&&f.magenta===0&&f.yellow===0&&f.black===0;
 case 'RGBColor':return f.red===255&&f.green===255&&f.blue===255;
 case 'GrayColor':return f.gray===0; // Illustrator actual GrayColor: 0 = white (reference PDF has a reversed description).
 case 'LabColor':return f.l===100&&f.a===0&&f.b===0;
 }
 return false;
}
function hasInk(color){return !!color&&color.typename!=='NoColor'&&!isWhite(color);}
function crossing(a){
 return a&&intersects(a,b)&&(a[0]<b[0]-.01||a[1]>b[1]+.01||a[2]>b[2]+.01||a[3]<b[3]-.01);
}
function intersectBounds(a,z){
 if(!a||!z)return a||z;
 if(!intersects(a,z))return null;
 return [Math.max(a[0],z[0]),Math.min(a[1],z[1]),Math.min(a[2],z[2]),Math.max(a[3],z[3])];
}
function crossesClip(a,clip){return crossing(clip?intersectBounds(a,clip):a);}
function clipBounds(o){
 if(!o.clipped)return null;
 for(var j=0;j<o.pageItems.length;j++){
  var child=o.pageItems[j];
  if(child.parent!==o)continue;
  if(child.typename==='PathItem'&&child.clipping)return child.geometricBounds;
  if(child.typename==='CompoundPathItem'&&child.pathItems.length&&child.pathItems[0].clipping)return child.geometricBounds;
 }
 return o.geometricBounds;
}
function visibleCrossing(o,clip){
 if(o.hidden||o.opacity===0||o.guides||o.clipping)return false;
 var j,child,mask,fill,stroke;
 if(o.typename==='GroupItem'){
  mask=clipBounds(o);
  if(mask){if(clip&&!intersects(clip,mask))return false;clip=clip?intersectBounds(clip,mask):mask;}
  for(j=0;j<o.pageItems.length;j++){
   child=o.pageItems[j];
   if(child.parent===o&&visibleCrossing(child,clip))return true;
  }
  return false;
 }
 if(o.typename==='CompoundPathItem'){
  if(!o.pathItems.length||o.pathItems[0].clipping)return false;
  child=o.pathItems[0];
  if(child.filled&&hasInk(child.fillColor)&&crossesClip(o.geometricBounds,clip))return true;
  if(child.stroked&&hasInk(child.strokeColor)&&child.strokeWidth>0&&crossesClip(o.visibleBounds,clip))return true;
  return false;
 }
 if(o.typename==='PathItem'){
  if(o.filled&&hasInk(o.fillColor)&&crossesClip(o.geometricBounds,clip))return true;
  if(o.stroked&&hasInk(o.strokeColor)&&o.strokeWidth>0&&crossesClip(o.visibleBounds,clip))return true;
  return false;
 }
 if(o.typename==='TextFrame'){
  // Mixed text can have undefined aggregate character attributes.
  try{
   var chars=o.textRange.characters;
   for(j=0;j<chars.length;j++){
    var ca=chars[j].characterAttributes;
    if(hasInk(ca.fillColor)||hasInk(ca.strokeColor))return crossesClip(o.visibleBounds,clip);
   }
   return false;
  }catch(ignore){return crossesClip(o.visibleBounds,clip);}
 }
 // Placed/raster artwork, meshes and other non-solid-color types retain the original bounds-based rule.
 return crossesClip(o.visibleBounds||o.geometricBounds,clip);
}
var expanded=[b[0]-3*mm,b[1]+3*mm,b[2]+3*mm,b[3]-3*mm];
for(i=0;i<d.pageItems.length;i++){
 var o=d.pageItems[i];
 if(selectedAncestor(o)||!usable(o)||o.parent.typename!=='Layer'||o.guides)continue;
 var a=o.geometricBounds, v=o.visibleBounds||a;
 if(intersects(a,expanded)||intersects(v,expanded)){
  extra.push(o);
  if(visibleCrossing(o,null))two=true;
 }
}
var existingBleed=two, bg=null;
for(i=src.length-1;i>=0&&!bg;i--)bg=background(src[i]);
for(i=extra.length-1;i>=0&&!bg;i--)bg=background(extra[i]);
// White is not an automatic colored background, even when other artwork already has bleed.
var autoColor=isWhite(bg)?null:bg;bg=autoColor;two=existingBleed||!!bg;
// b1.03: certify a single solid color along the complete four finish edges.
// Inspect paint in document stacking order. Unknown shapes/effects on a visible edge
// prevent certification; they must never be mistaken for a uniform background.
var edgeTol=0.005;
function solidColorKey(f){
 if(!hasInk(f))return null;
 switch(f.typename){
 case 'CMYKColor':return 'C|'+[f.cyan,f.magenta,f.yellow,f.black].join('|');
 case 'RGBColor':return 'R|'+[f.red,f.green,f.blue].join('|');
 case 'GrayColor':return 'G|'+f.gray;
 case 'LabColor':return 'L|'+[f.l,f.a,f.b].join('|');
 case 'SpotColor':try{return 'S|'+encodeURIComponent(f.spot.name)+'|'+f.tint;}catch(ignore){return null;}
 }
 return null;
}
function plainPaint(o){
 if(typeof o.opacity==='number'&&o.opacity<99.999)return false;
 try{if(typeof BlendModes!=='undefined'&&o.blendingMode!==undefined&&o.blendingMode!==BlendModes.NORMAL)return false;}catch(ignore){}
 return true;
}
function samePoint(a,z){return Math.abs(a[0]-z[0])<=edgeTol&&Math.abs(a[1]-z[1])<=edgeTol;}
function straightHandle(h,a,z){
 if(!h)return false;
 if(Math.abs(a[0]-z[0])<=edgeTol)return Math.abs(h[0]-a[0])<=edgeTol&&h[1]>=Math.min(a[1],z[1])-edgeTol&&h[1]<=Math.max(a[1],z[1])+edgeTol;
 if(Math.abs(a[1]-z[1])<=edgeTol)return Math.abs(h[1]-a[1])<=edgeTol&&h[0]>=Math.min(a[0],z[0])-edgeTol&&h[0]<=Math.max(a[0],z[0])+edgeTol;
 return false;
}
function rectangleShape(o){
 if(!o.closed||o.typename!=='PathItem')return false;
 try{
  var pp=o.pathPoints,a=o.geometricBounds,area=(a[2]-a[0])*(a[1]-a[3]);
  if(pp.length<4||area<=0||Math.abs(Math.abs(o.area)-area)>Math.max(.01,area*.00001))return false;
  for(var j=0;j<pp.length;j++){
   var v=pp[j].anchor,n=pp[(j+1)%pp.length].anchor;
   if(!straightHandle(pp[j].rightDirection,v,n)||!straightHandle(pp[(j+1)%pp.length].leftDirection,v,n))return false;
   if(Math.abs(v[0]-n[0])>edgeTol&&Math.abs(v[1]-n[1])>edgeTol)return false;
   if(Math.abs(v[0]-a[0])>edgeTol&&Math.abs(v[0]-a[2])>edgeTol&&Math.abs(v[1]-a[1])>edgeTol&&Math.abs(v[1]-a[3])>edgeTol)return false;
  }
  return true;
 }catch(ignore){return false;}
}
function clippingRectangle(o){
 for(var j=0;j<o.pageItems.length;j++){
  var child=o.pageItems[j];
  if(child.parent!==o)continue;
  if(child.typename==='PathItem'&&child.clipping)return rectangleShape(child)?child.geometricBounds:null;
  if(child.typename==='CompoundPathItem'&&child.pathItems.length&&child.pathItems[0].clipping){
   return child.pathItems.length===1&&rectangleShape(child.pathItems[0])?child.geometricBounds:null;
  }
 }
 return null;
}
function edgeInterval(a,k){
 // Coordinates are those of the actual finish box, before any user resize.
 if(!a)return null;
 var at=k===0?b[1]:k===1?b[3]:k===2?b[0]:b[2];
 var horizontal=k<2,lo,hi;
 if(horizontal){
  if(a[1]<at-edgeTol||a[3]>at+edgeTol)return null;
  if(k===0&&a[3]>=at-edgeTol||k===1&&a[1]<=at+edgeTol)return null;
  lo=Math.max(b[0],a[0]);hi=Math.min(b[2],a[2]);
 }else{
  if(a[0]>at+edgeTol||a[2]<at-edgeTol)return null;
  if(k===2&&a[2]<=at+edgeTol||k===3&&a[0]>=at-edgeTol)return null;
  lo=Math.max(b[3],a[3]);hi=Math.min(b[1],a[1]);
 }
 return hi-lo>edgeTol?[lo,hi]:null;
}
function edgeRelevant(a){for(var j=0;j<4;j++)if(edgeInterval(a,j))return true;return false;}
// The 1218-1 case: a single solid rectangle, or abutting rectangles of the
// same color which together cover the complete finish. No printed grid lines.
function solidTiledColor(paints){
 if(!paints.length||paints.length>500)return null;
 var rects=[],xs=[b[0],b[2]],key=null,color=null,tol=edgeTol;
 for(var j=0;j<paints.length;j++){
  var p=paints[j],a=intersectBounds(p.a,b);if(!a)continue;
  if(!p.key||key&&p.key!==key)return null;
  if(!key){key=p.key;color=p.color;}
  rects.push(a);xs.push(a[0],a[2]);
 }
 if(!rects.length)return null;
 xs.sort(function(a,z){return a-z;});
 for(j=1;j<xs.length;j++){
  if(xs[j]-xs[j-1]<=tol)continue;
  var x=(xs[j]+xs[j-1])/2,ys=[];
  for(var k=0;k<rects.length;k++)if(rects[k][0]<=x&&rects[k][2]>=x)ys.push([rects[k][3],rects[k][1]]);
  ys.sort(function(a,z){return a[0]-z[0];});
  var y=b[3];
  for(k=0;k<ys.length;k++){if(ys[k][0]>y+tol)break;if(ys[k][1]>y)y=ys[k][1];}
  if(y<b[1]-tol)return null;
 }
 return color;
}
function uniformEdgeColor(removeSelectedStroke){
 var paints=[],ordered=orderedCandidates(src.concat(extra));
 var j,k;
 function append(a,clip,f,known){
  if(clip){if(!intersects(a,clip))return;a=intersectBounds(a,clip);}
  if(!intersects(a,b)&&!edgeRelevant(a))return;
  var key=known?solidColorKey(f):null;
  paints.push({a:a,key:key,color:key?f:null});
 }
 function stripStroke(o){return removeSelectedStroke&&selectedAncestor(o);}
 function pathPaint(o,a,v,clip,rect,ignoreStroke){
  var plain=plainPaint(o);
  if(!ignoreStroke&&o.stroked&&o.strokeWidth>0&&hasInk(o.strokeColor)){
   // Bounding boxes of strokes alone do not prove that every point is painted.
   // For a straight rectangle, only the border bands can affect an edge.
   if(rect){
    var pad=o.strokeWidth,inner=[a[0]+pad,a[1]-pad,a[2]-pad,a[3]+pad];
    if(inner[0]<inner[2]&&inner[3]<inner[1]){
     append([v[0],v[1],v[2],inner[1]],clip,null,false);
     append([v[0],inner[3],v[2],v[3]],clip,null,false);
     append([v[0],inner[1],inner[0],inner[3]],clip,null,false);
     append([inner[2],inner[1],v[2],inner[3]],clip,null,false);
    }else append(v,clip,null,false);
   }else append(v,clip,null,false);
  }
  if(o.filled&&hasInk(o.fillColor))append(a,clip,o.fillColor,rect&&plain&&!o.fillOverprint);
 }
 function visit(o,clip){
  if(o.hidden||o.opacity===0||o.guides||o.clipping)return;
  var a=o.geometricBounds,v=o.visibleBounds||a,j,child,mask,zone;
  if(clip){zone=intersectBounds(v,clip);if(!zone)return;}else zone=v;
  if(!intersects(zone,b)&&!edgeRelevant(zone))return;
  if(o.typename==='GroupItem'){
   if(!plainPaint(o)){append(v,clip,null,false);return;}
   if(o.clipped){
    mask=clippingRectangle(o);
    if(!mask){append(v,clip,null,false);return;}
    if(clip){if(!intersects(clip,mask))return;mask=intersectBounds(clip,mask);}
    clip=mask;
   }
   for(j=0;j<o.pageItems.length;j++){child=o.pageItems[j];if(child.parent===o)visit(child,clip);}
   return;
  }
  if(o.typename==='PathItem'){pathPaint(o,a,v,clip,rectangleShape(o),stripStroke(o));return;}
  if(o.typename==='CompoundPathItem'){
   if(!o.pathItems.length||o.pathItems[0].clipping)return;
   child=o.pathItems[0];pathPaint(child,a,v,clip,o.pathItems.length===1&&rectangleShape(child)&&plainPaint(o),stripStroke(o));return;
  }
  if(o.typename==='TextFrame'){
   try{
    var chars=o.textRange.characters,ink=false;
    for(j=0;j<chars.length;j++){var ca=chars[j].characterAttributes;if(hasInk(ca.fillColor)||(!stripStroke(o)&&hasInk(ca.strokeColor))){ink=true;break;}}
    if(!ink)return;
   }catch(ignore){}
  }
  append(v,clip,null,false);
 }
 try{
  for(j=0;j<ordered.length;j++)visit(ordered[j],null);
  var tiled=solidTiledColor(paints);if(tiled)return tiled;
  var color=null,key=null;
  for(var side=0;side<4;side++){
   var gaps=[side<2?[b[0],b[2]]:[b[3],b[1]]];
   for(j=0;j<paints.length&&gaps.length;j++){
    var mark=paints[j],iv=edgeInterval(mark.a,side);
    if(!iv)continue;
    var next=[];
    for(k=0;k<gaps.length;k++){
     var g=gaps[k],lo=Math.max(g[0],iv[0]),hi=Math.min(g[1],iv[1]);
     if(hi-lo<=edgeTol){next.push(g);continue;}
     if(!mark.key||key&&key!==mark.key)return null;
     if(!key){key=mark.key;color=mark.color;}
     if(lo-g[0]>edgeTol)next.push([g[0],lo]);
     if(g[1]-hi>edgeTol)next.push([hi,g[1]]);
    }
    gaps=next;
   }
   if(gaps.length)return null;
  }
  return color;
 }catch(ignore){return null;}
}
var edgeColorRemoved=uniformEdgeColor(true),edgeColorKept=hasSelectedStroke?uniformEdgeColor(false):edgeColorRemoved;
var edgeColor=edgeColorRemoved,whole=false,activeBleedColor=autoColor;
var orientationPrefs=new File(Folder.userData.fsName+'/TackImposition_orientation.txt'), savedOrientation=-1;
try{if(orientationPrefs.exists&&orientationPrefs.open('r')){var ot=orientationPrefs.read();orientationPrefs.close();if(/^[01]$/.test(ot))savedOrientation=Number(ot);}}catch(ignore){}
// Version-independent settings. Legacy b1.00/b1.01 margin, mark, and orientation files
// are read as defaults when the unified file does not yet exist.
var settingsFile=new File(Folder.userData.fsName+'/Imposition_settings.txt');
// The standard sizes are seeds only. Every saved paper is editable in the ordered list.
var standardPapers=[{name:'A4',w:210,h:297},{name:'A3',w:297,h:420},{name:'A5',w:148,h:210},{name:'B4',w:257,h:364},{name:'B5',w:182,h:257}];
var papers=standardPapers.slice(0), savedPaper=0, customW='210',customH='297',savedAuto=true,savedCMYK=['','','',''],savedDirection=3,savedStrokeMode=1;
function paperNumber(t){return /^\s*(?:\d+(?:\.\d+)?|\.\d+)\s*$/.test(t)&&isFinite(Number(t))&&Number(t)>0&&Number(t)<=5779.55;}
function validMargin(t){return /^(?:[0-9]|1[0-5])$/.test(String(t));}
function validChannel(t){return /^\s*(?:\d+(?:\.\d*)?|\.\d+)\s*$/.test(t)&&isFinite(Number(t))&&Number(t)>=0&&Number(t)<=100;}
function readSettings(){
 var legacyUsers=[],newPapers=[],newList=false,newSelection=-1,legacySelection=0;
 try{
  settingsFile.encoding='UTF-8';
  if(!settingsFile.exists||!settingsFile.open('r'))return;
  var rows=settingsFile.read().split(/\r\n|\n|\r/);settingsFile.close();
  if(rows[0].replace(/^\uFEFF/,'')!=='Imposition settings 1')return;
  for(var j=1;j<rows.length;j++){
   var v=rows[j].split('=');if(v.length!==2)continue;
   var key=v[0],val=v[1],a=val.split(',');
   if(key==='paper'&&/^\d+$/.test(val))legacySelection=Number(val);
   else if(key==='paperListV2'&&val==='1')newList=true;
   else if(key==='paperSelectedV2'&&/^\d+$/.test(val))newSelection=Number(val);
   else if(key==='paperItemV2'&&a.length===3&&paperNumber(a[1])&&paperNumber(a[2])){
    try{var pn=decodeURIComponent(a[0]);if(pn)newPapers.push({name:pn,w:Number(a[1]),h:Number(a[2])});}catch(ignore){}
   }
   else if(key==='custom'&&a.length===2&&paperNumber(a[0])&&paperNumber(a[1])){customW=a[0];customH=a[1];}
   else if(key==='user'&&a.length===3&&paperNumber(a[1])&&paperNumber(a[2])){
    try{var n=decodeURIComponent(a[0]);if(n)legacyUsers.push({name:n,w:Number(a[1]),h:Number(a[2])});}catch(ignore){}
   }
   else if(key==='margins'&&a.length===5&&/^[01]$/.test(a[0])&&validMargin(a[1])&&validMargin(a[2])&&validMargin(a[3])&&validMargin(a[4])){
    savedCommon=a[0]==='1';for(var k=0;k<4;k++)margins[k]=Number(a[savedCommon?1:k+1]);
   }
   else if(key==='mark'&&validMark(val))markWidth=Number(val);
   else if(key==='orientation'&&/^[01]$/.test(val))savedOrientation=Number(val);
   else if(key==='background'&&/^[01]$/.test(val))savedAuto=val==='1';
   else if(key==='cmyk'&&a.length===4){for(var k=0;k<4;k++)savedCMYK[k]=validChannel(a[k])?a[k]:'';}
   else if(key==='direction'&&/^[0-3]$/.test(val))savedDirection=Number(val);
   else if(key==='strokeMode'&&/^[1-3]$/.test(val))savedStrokeMode=val==='3'?4:Number(val);
   else if(key==='strokeModeV2'&&/^[1-4]$/.test(val))savedStrokeMode=Number(val);
  }
 }catch(e){try{settingsFile.close();}catch(ignore){}}
 if(newList){
  // An empty list is intentional (all paper presets were deleted).
  papers=newPapers;
  savedPaper=newSelection>=0&&newSelection<=papers.length?newSelection:0;
 }else{
  papers=standardPapers.concat(legacyUsers);
  // Old order was standards, custom size, then registered sizes.
  if(legacySelection<5)savedPaper=legacySelection;
  else if(legacySelection===5)savedPaper=papers.length;
  else savedPaper=legacySelection-1<papers.length?legacySelection-1:0;
 }
}
readSettings();
// Keep the last committed dialog settings separate from registration/deletion.
var committed={paper:savedPaper,customW:customW,customH:customH,common:savedCommon,margins:margins.slice(0),mark:markWidth,orientation:savedOrientation,auto:savedAuto,cmyk:savedCMYK.slice(0),direction:savedDirection,strokeMode:savedStrokeMode};
function writeSettings(state){
 // Also emit a best-effort legacy selection and user list for older versions.
 var legacyRows=[],legacyPaper=5;
 for(var j=0;j<papers.length;j++){
  var pp=papers[j],standard=-1;
  for(var k=0;k<standardPapers.length;k++){
   var base=standardPapers[k];
   if(pp.name===base.name&&pp.w===base.w&&pp.h===base.h){standard=k;break;}
  }
  if(standard<0){
   if(j===state.paper)legacyPaper=6+legacyRows.length;
   legacyRows.push('user='+encodeURIComponent(pp.name)+','+pp.w+','+pp.h);
  }else if(j===state.paper)legacyPaper=standard;
 }
 var rows=['Imposition settings 1','paper='+legacyPaper,'custom='+state.customW+','+state.customH,'margins='+(state.common?'1':'0')+','+state.margins.join(','),'mark='+state.mark,'orientation='+state.orientation,'background='+(state.auto?'1':'0'),'direction='+state.direction,'cmyk='+state.cmyk.join(','),'strokeMode='+Math.min(3,state.strokeMode),'strokeModeV2='+state.strokeMode];
 rows=rows.concat(legacyRows);
 rows.push('paperListV2=1','paperSelectedV2='+state.paper);
 for(var j=0;j<papers.length;j++){var p=papers[j];rows.push('paperItemV2='+encodeURIComponent(p.name)+','+p.w+','+p.h);}
 try{settingsFile.encoding='UTF-8';if(!settingsFile.open('w'))throw new Error('設定ファイルを開けません');if(!settingsFile.write(rows.join('\n')))throw new Error('書き込みに失敗しました');settingsFile.close();return true;}
 catch(e){try{settingsFile.close();}catch(ignore){}alert('設定を保存できませんでした。\n'+e);return false;}
}
function saveSettings(){
 // The dialog is validated before committing its settings.
 var values=[];for(var j=0;j<4;j++)values.push(validChannel(channels[j].text)?String(Number(channels[j].text)):'');
 var state={paper:paperSelect.selection.index,customW:customW,customH:customH,common:common.value,margins:margins.slice(0),mark:markWidth,orientation:chosen,auto:autoBG.value,cmyk:values,direction:getDirection(),strokeMode:hasSelectedStroke?getStrokeMode():committed.strokeMode};
 if(writeSettings(state)){committed=state;return true;}
 return false;
}
var win=new Window('dialog','Imposition b1.2');win.orientation='column';win.alignChildren='fill';win.spacing=4;win.margins=10;
var paperPanel=win.add('panel',undefined,'用紙サイズ');paperPanel.orientation='column';paperPanel.alignChildren='fill';paperPanel.spacing=4;paperPanel.margins=[10,14,10,7];
var paperTop=paperPanel.add('group');paperTop.spacing=5;
function paperTitle(p){return p.name+' ('+p.w+' × '+p.h+' mm)';}
function paperLabels(){
 var labels=[];for(var j=0;j<papers.length;j++)labels.push(paperTitle(papers[j]));
 labels.push('任意サイズ');return labels;
}
var paperSelect=paperTop.add('dropdownlist',undefined,paperLabels());paperSelect.preferredSize=[230,-1];
paperSelect.selection=savedPaper;
var paperFields=paperPanel.add('group');paperFields.spacing=5;paperFields.add('statictext',undefined,'幅 mm');var paperW=paperFields.add('edittext',undefined,'210');paperW.characters=8;paperFields.add('statictext',undefined,'高さ mm');var paperH=paperFields.add('edittext',undefined,'297');paperH.characters=8;
var userRow=paperTop.add('group');userRow.spacing=4;
var userSave=userRow.add('button',undefined,'登録');
var paperReorder=userRow.add('button',undefined,'用紙整理');paperReorder.helpTip='用紙一覧の並べ替え・削除';
var previousCustom=savedPaper===papers.length,syncingPaper=false;
function rememberCustom(){
 if(previousCustom&&paperNumber(paperW.text)&&paperNumber(paperH.text)){
  customW=String(Number(paperW.text));customH=String(Number(paperH.text));
 }
}
function applyPaper(redraw){
 var k=paperSelect.selection.index,isCustom=k===papers.length;
 paperW.enabled=paperH.enabled=isCustom;
 if(isCustom){paperW.text=customW;paperH.text=customH;}
 else{paperW.text=String(papers[k].w);paperH.text=String(papers[k].h);}
 previousCustom=isCustom;
 userSave.enabled=isCustom;
 paperReorder.enabled=papers.length>0;
 if(redraw)update();
}
function refreshPaper(k){
 // Rebuild from the data model, including the undeletable custom entry at the end.
 syncingPaper=true;
 try{
  while(paperSelect.items.length)paperSelect.remove(paperSelect.items[paperSelect.items.length-1]);
  var labels=paperLabels();
  for(var j=0;j<labels.length;j++)paperSelect.add('item',labels[j]);
  paperSelect.selection=k;
 }finally{syncingPaper=false;}
 applyPaper(true);
}
function commitPaperChange(k){
 // Paper management is saved immediately. Other dialog settings are committed only on Execute.
 var state={};for(var key in committed)if(committed.hasOwnProperty(key))state[key]=committed[key];
 state.paper=k;state.customW=customW;state.customH=customH;
 if(!writeSettings(state))return false;
 committed=state;return true;
}
applyPaper(false);
var fields=win.add('group');fields.spacing=6;fields.alignment=['center','top'];fields.add('statictext',undefined,'アートワークサイズ');fields.add('statictext',undefined,'横 mm');var ew=fields.add('edittext',undefined,ow.toFixed(3));ew.characters=9;fields.add('statictext',undefined,'縦 mm');var eh=fields.add('edittext',undefined,oh.toFixed(3));eh.characters=9;
// A stroke decision is shown only when there is a configured stroke on the selection.
var strokeButtons=[],strokePanel=null;
if(hasSelectedStroke){
 strokePanel=win.add('panel',undefined,'線の処理方法');
 strokePanel.orientation='column';strokePanel.alignChildren='left';strokePanel.spacing=2;strokePanel.margins=[10,14,10,7];
 var strokeRow=strokePanel.add('group');strokeRow.spacing=8;
 var strokeRow2=strokePanel.add('group');strokeRow2.spacing=8;
 strokeButtons[0]=strokeRow.add('radiobutton',undefined,'線の色を削除して1本裁');
 strokeButtons[1]=strokeRow.add('radiobutton',undefined,'線の色を残して1本裁');
 strokeButtons[2]=strokeRow2.add('radiobutton',undefined,'線の色を削除して2本裁');
 strokeButtons[3]=strokeRow2.add('radiobutton',undefined,'線の色を残して2本裁');
 strokeButtons[savedStrokeMode-1].value=true;
 for(var st=0;st<4;st++)(function(index){
  strokeButtons[index].onClick=function(){
   for(var j=0;j<4;j++)strokeButtons[j].value=j===index;
   update(true);
  };
 })(st);
}
function getStrokeMode(){
 if(!hasSelectedStroke)return 0;
 for(var j=0;j<strokeButtons.length;j++)if(strokeButtons[j].value)return j+1;
 return 1;
}
var mp=win.add('panel',undefined,'プリント余白設定（0～15mm・整数）');mp.orientation='column';mp.alignChildren='center';mp.spacing=3;mp.margins=[10,14,10,7];
var modesM=mp.add('group'), common=modesM.add('radiobutton',undefined,'4辺共通'), individual=modesM.add('radiobutton',undefined,'4辺個別');common.value=savedCommon;individual.value=!savedCommon;modesM.spacing=8;var printLabel=modesM.add('statictext',undefined,'プリントサイズ 190 × 277 mm');
var mf=[];function marginField(parent,k,label){var g=parent.add('group');g.spacing=3;g.add('statictext',undefined,label);mf[k]=g.add('edittext',undefined,String(margins[k]));mf[k].characters=3;g.add('statictext',undefined,'mm');}
var marginRow=mp.add('group');marginRow.spacing=7;marginField(marginRow,0,'上');marginField(marginRow,2,'下');marginField(marginRow,3,'左');marginField(marginRow,1,'右');

var modeLabelHost=win.add('group');modeLabelHost.alignment=['fill','top'];modeLabelHost.alignChildren=['center','center'];modeLabelHost.spacing=0;
var modeLabel=null,modeLabelValue='';
function showCutMode(text){
 if(modeLabel&&modeLabelValue===text)return;
 if(modeLabel)modeLabelHost.remove(modeLabel);
 modeLabelValue=text;
 modeLabel=modeLabelHost.add('statictext',undefined,text);
 modeLabel.alignment=['center','center'];
 modeLabelHost.layout.layout(true);
}

var previewSize=hasSelectedStroke?[210,200]:[210,226];var opts=win.add('group'), panels=[], holders=[], radios=[], labels=[], plans=[], chosen=savedOrientation===1?1:0;opts.alignment=['center','top'];opts.alignChildren=['center','top'];opts.spacing=14;
for(i=0;i<2;i++){var col=opts.add('group');col.orientation='column';col.alignChildren='center';col.spacing=3;radios[i]=col.add('radiobutton',undefined,i?'90度回転配置':'通常配置');holders[i]=col.add('group');holders[i].orientation='stack';holders[i].margins=0;holders[i].preferredSize=previewSize;holders[i].minimumSize=previewSize;labels[i]=col.add('statictext',undefined,' ',{multiline:true});labels[i].preferredSize=[210,34];}
var note=win.add('statictext',undefined,'サイズ変更は複製にのみ適用（原稿は変更しません）。');note.alignment=['center','top'];
var bleedRow=win.add('panel',undefined,'背景色の設定（塗り足し 3mm）');bleedRow.orientation='column';bleedRow.alignChildren='left';bleedRow.spacing=3;bleedRow.margins=[10,14,10,7];
var modes=bleedRow.add('group');var autoBG=modes.add('radiobutton',undefined,'自動検出');var manualBG=modes.add('radiobutton',undefined,'CMYK手入力');autoBG.value=savedAuto;manualBG.value=!savedAuto;
var bgLabel=modes.add('statictext',undefined,edgeColor?'4辺同一色を検出':bg?'背景色検出済み':existingBleed?'既存塗り足しを検出':'背景色未検出');
var inputs=bleedRow.add('group'), channels=[], names=['C','M','Y','K'];inputs.spacing=4;
for(var si=0;si<4;si++){inputs.add('statictext',undefined,names[si]);channels[si]=inputs.add('edittext',undefined,savedCMYK[si]);channels[si].characters=5;inputs.add('statictext',undefined,'%');}
inputs.enabled=!savedAuto;
autoBG.onClick=function(){inputs.enabled=false;update();};manualBG.onClick=function(){inputs.enabled=true;update();};

function manualColor(){var values=[];for(var j=0;j<4;j++){var t=channels[j].text;if(!/^\s*(?:\d+(?:\.\d*)?|\.\d+)\s*$/.test(t)||!isFinite(Number(t))||Number(t)<0||Number(t)>100)return null;values.push(Number(t));}var color=new CMYKColor();color.cyan=values[0];color.magenta=values[1];color.yellow=values[2];color.black=values[3];return color;}
var lower=win.add('group');lower.spacing=8;lower.alignment=['center','top'];lower.alignChildren=['left','top'];var markPanel=lower.add('panel',undefined,'トンボ設定');markPanel.orientation='row';markPanel.spacing=4;markPanel.margins=[8,14,8,7];markPanel.add('statictext',undefined,'トンボの太さ');var markField=markPanel.add('edittext',undefined,String(markWidth));markField.characters=6;markPanel.add('statictext',undefined,'pt（0.01～3.00）');
var positionPanel=lower.add('panel',undefined,'新規アートボードの作成位置');positionPanel.spacing=5;positionPanel.margins=[8,14,8,7];
positionPanel.orientation='row';
var directions=['上','下','左','右'], directionButtons=[];
for(var di=0;di<4;di++)directionButtons[di]=positionPanel.add('radiobutton',undefined,directions[di]);
directionButtons[savedDirection].value=true;
function getDirection(){for(var j=0;j<4;j++)if(directionButtons[j].value)return j;return 3;}
var buttons=win.add('group');buttons.alignment='right';buttons.spacing=5;var ok=buttons.add('button',undefined,'面付け実行',{name:'ok'});buttons.add('button',undefined,'キャンセル',{name:'cancel'});
// Pattern 2 retains the complete original stroke; no artificial bleed is added.
function oneCutCandidates(){
 var candidates=src.slice(0);
 for(var j=0;j<extra.length;j++)if(intersects(extra[j].geometricBounds,b))candidates.push(extra[j]);
 return orderedCandidates(candidates);
}
var retainedCandidates=oneCutCandidates();
function retainedPads(w,h,rotated){
 // Original visible overhang relative to the geometric finish. Stroke widths
 // remain unchanged on resize; account conservatively for other scaled effects.
 var sx=(rotated?h:w)/ow,sy=(rotated?w:h)/oh,pad=[0,0,0,0],j;
 for(j=0;j<retainedCandidates.length;j++){
  var o=retainedCandidates[j],g=o.geometricBounds,v=o.visibleBounds||g;
  pad[0]=Math.max(pad[0],(g[1]-b[1])*sy+Math.max(0,v[1]-g[1])*Math.max(1,sy));
  pad[1]=Math.max(pad[1],(g[2]-b[2])*sx+Math.max(0,v[2]-g[2])*Math.max(1,sx));
  pad[2]=Math.max(pad[2],(b[3]-g[3])*sy+Math.max(0,g[3]-v[3])*Math.max(1,sy));
  pad[3]=Math.max(pad[3],(b[0]-g[0])*sx+Math.max(0,g[0]-v[0])*Math.max(1,sx));
 }
 for(j=0;j<4;j++)pad[j]/=mm;
 return rotated?[pad[1],pad[2],pad[3],pad[0]]:pad;
}
function physicalWidth(p){return p.c*p.w+p.pad[1]+p.pad[3];}
function physicalHeight(p){return p.r*p.h+p.pad[0]+p.pad[2];}
function originMM(p){
 return [margins[3]+p.pad[3]+(PW-physicalWidth(p))/2,margins[0]+p.pad[0]+(PH-physicalHeight(p))/2];
}
function plan(w,h,rotated){
 var mode=getStrokeMode(),outer=whole?bleedSize:0,keepStroke=mode===2;
 var pad=keepStroke?retainedPads(w,h,rotated):[outer,outer,outer,outer];
 if(two){w+=2*bleedSize;h+=2*bleedSize;}
 var c=Math.max(0,Math.floor((PW-pad[1]-pad[3]+1e-8)/w)),r=Math.max(0,Math.floor((PH-pad[0]-pad[2]+1e-8)/h));
 return {w:w,h:h,c:c,r:r,n:c*r,outer:outer,pad:pad,keepStroke:keepStroke,isTwo:two,strokeMode:mode,rotated:!!rotated,finishW:w-(two?2*bleedSize:0),finishH:h-(two?2*bleedSize:0)};
}
function chooseBleed(){
 var mode=getStrokeMode(),manual=manualBG.value;
 edgeColor=mode===2||mode===4?edgeColorKept:edgeColorRemoved;
 autoBG.enabled=manualBG.enabled=mode!==2;inputs.enabled=mode!==2&&manual;
 if(mode===2){
  whole=false;two=false;activeBleedColor=null;
  bgLabel.text='外周は元の線を使用';return;
 }
 if(mode===1){
  whole=!!edgeColor||manual;
  two=false;
 }else if(mode===3||mode===4){
  whole=false;two=true;
 }else{
  whole=!!edgeColor;
  two=!whole&&(existingBleed||!!autoColor||manual);
 }
 activeBleedColor=manual?manualColor():whole?edgeColor:two?(autoColor||edgeColor):null;
 bgLabel.text=edgeColor?'4辺同一色を検出':autoColor?'背景色検出済み':existingBleed?'既存塗り足しを検出':'背景色未検出';
}
// Return only the four strips outside the finished grid (no ink added behind the cells).
// Rectangle arguments are in Illustrator order: top, left, width, height.
function outsideRects(p,x,y,unit){
 var pad=p.outer*unit,w=p.c*p.w*unit,h=p.r*p.h*unit;
 return [[y+pad,x-pad,w+2*pad,pad],[y-h,x-pad,w+2*pad,pad],[y,x-pad,pad,h],[y,x+w,pad,h]];
}
function bleedLabel(p){
 if(!p)return '寸法を入力してください';
 if(p.isTwo)return '2本裁（各面3mm塗り足し）';
 if(p.keepStroke)return '1本裁（線の色を保持・外周は元の線）';
 if(p.outer>0)return '1本裁（外周のみ3mm塗り足し）';
 return '1本裁（塗り足しなし）';
}
var previewKey='';
function update(force){
 chooseBleed();
 var mv=true;
 for(var j=0;j<4;j++){if(!validMargin(mf[j].text))mv=false;else margins[j]=Number(mf[j].text);mf[j].enabled=!common.value||j===0;}
 var pv=paperNumber(paperW.text)&&paperNumber(paperH.text);
 if(pv){W=Number(paperW.text);H=Number(paperH.text);}
 PW=W-margins[1]-margins[3];PH=H-margins[0]-margins[2];pv=pv&&PW>0&&PH>0;
 printLabel.text=!pv?'用紙寸法は余白合計より大きくしてください':mv?'プリントサイズ '+Number(PW.toFixed(3))+' × '+Number(PH.toFixed(3))+' mm':'余白は0～15の整数を入力してください';
 var w=Number(ew.text),h=Number(eh.text),valid=pv&&mv&&isFinite(w)&&isFinite(h)&&w>0&&h>0;
 plans=valid?[plan(w,h,false),plan(h,w,true)]:[];
 for(var k=0;k<2;k++){
  var p=plans[k];
  labels[k].text=p?p.c+' 列 × '+p.r+' 段 = '+p.n+' 面\n'+physicalWidth(p).toFixed(2)+' × '+physicalHeight(p).toFixed(2)+' mm':'寸法を入力してください';
  radios[k].enabled=!!(p&&p.n>0&&p.n<=5000);
 }
 if(!radios[chosen].enabled&&radios[1-chosen].enabled)chosen=1-chosen;
 radios[0].value=chosen===0;radios[1].value=chosen===1;
 showCutMode(bleedLabel(plans[chosen]));
 // Keep OK available for invalid input so the existing explicit validation can explain it.
 ok.enabled=true;
 var key=[W,H,PW,PH,margins.join(','),w,h,two,whole,getStrokeMode(),chosen,markField.text,valid].join('|');
 if(force===true||key!==previewKey||!panels[0]){
  previewKey=key;rebuildPreviews();
 }
}
function selectPreview(k){
 if(!radios[k].enabled||chosen===k)return;
 chosen=k;update();
}
function rebuildPreviews(){
 // Recreate the custom-drawn controls; hiding/showing previously left stale previews on Illustrator.
 // The fixed-size holders keep the UI layout and focus on the input fields stable.
 for(var k=0;k<2;k++){
  if(panels[k])holders[k].remove(panels[k]);
  var p=holders[k].add('panel');panels[k]=p;p.preferredSize=previewSize;p.minimumSize=previewSize;p.alignment=['fill','fill'];p.onDraw=draw(k);
  (function(index,panel){panel.addEventListener('mousedown',function(){selectPreview(index);});})(k,p);
  holders[k].layout.layout(true);
 }
 if(win.visible){modeLabelHost.layout.layout(true);opts.layout.layout(true);win.layout.layout(true);win.update();}
}
function emitMarks(p,x0,y0,mm,line){var c,r,j;
var x1=x0+p.c*p.w*mm,y1=y0-p.r*p.h*mm,gap=1*mm,len=5*mm,off=3*mm;
if(p.pad[0]||p.pad[1]||p.pad[2]||p.pad[3]){
 var yt=y0+p.pad[0]*mm,yb=y1-p.pad[2]*mm,xl=x0-p.pad[3]*mm,xr=x1+p.pad[1]*mm;
 // Single shared cut lines are extended only outside the external bleed.
 for(c=0;c<=p.c;c++){var x=x0+c*p.w*mm;line(x,yt+gap,x,yt+gap+len);line(x,yb-gap,x,yb-gap-len);}
 for(r=0;r<=p.r;r++){var y=y0-r*p.h*mm;line(xl-gap,y,xl-gap-len,y);line(xr+gap,y,xr+gap+len,y);}
 // Outside pair of the corner crop marks follows the bleed boundary.
 for(var a=0;a<2;a++)for(var j=0;j<2;j++){
  var xx=a?xr:xl,yy=j?yb:yt,dx=a?1:-1,dy=j?-1:1;
  if(p.pad[a?1:3]>0)line(xx,yy+dy*gap,xx,yy+dy*(gap+len));
  if(p.pad[j?2:0]>0)line(xx+dx*gap,yy,xx+dx*(gap+len),yy);
 }
 var cx=(x0+x1)/2,cy=(y0+y1)/2;
 for(j=0;j<2;j++){
  var yy=j?yb-gap-3*mm:yt+gap+3*mm;line(cx-4*mm,yy,cx+4*mm,yy);line(cx,yy-2*mm,cx,yy+2*mm);
  var xx=j?xr+gap+3*mm:xl-gap-3*mm;line(xx,cy-4*mm,xx,cy+4*mm);line(xx-2*mm,cy,xx+2*mm,cy);
 }
 return;
}

if(p.isTwo){for(c=0;c<p.c;c++){for(var side=0;side<2;side++){var x=x0+(c*p.w+(side?p.w-3:3))*mm;line(x,y0+gap,x,y0+gap+len);line(x,y1-gap,x,y1-gap-len);}}for(r=0;r<p.r;r++){for(var side=0;side<2;side++){var y=y0-(r*p.h+(side?p.h-3:3))*mm;line(x0-gap,y,x0-gap-len,y);line(x1+gap,y,x1+gap+len,y);}}}else{for(c=0;c<=p.c;c++){var x=x0+c*p.w*mm;line(x,y0+gap,x,y0+gap+len);line(x,y1-gap,x,y1-gap-len);}for(r=0;r<=p.r;r++){var y=y0-r*p.h*mm;line(x0-gap,y,x0-gap-len,y);line(x1+gap,y,x1+gap+len,y);}
// Double corner marks, with 3 mm offset, and center marks.
for(var a=0;a<2;a++)for(var j=0;j<2;j++){var xx=a?x1:x0,yy=j?y1:y0,dx=a?1:-1,dy=j?-1:1;line(xx+dx*off,yy,xx+dx*off,yy+dy*(gap+len));line(xx,yy+dy*off,xx+dx*(gap+len),yy+dy*off);}
}
var cx=(x0+x1)/2,cy=(y0+y1)/2;for(j=0;j<2;j++){var yy=j?y1-gap-3*mm:y0+gap+3*mm;line(cx-4*mm,yy,cx+4*mm,yy);line(cx,yy-2*mm,cx,yy+2*mm);var xx=j?x1+gap+3*mm:x0-gap-3*mm;line(xx,cy-4*mm,xx,cy+4*mm);line(xx-2*mm,cy,xx+2*mm,cy);}
}
// All preview ink uses a fixed visual order: fills, stroke bands, trim marks,
// then the deep-blue dashed finish boundary. No dashed path is exported.
function previewStrokeBands(p){
 if(p.strokeMode!==2&&p.strokeMode!==4)return null;
 var pad=retainedPads(p.finishW,p.finishH,p.rotated);
 return pad;
}
function emitFinishDashes(p,l,t,scale,line){
 // Dash lengths are in display pixels, independent of the paper zoom.
 function dashed(x1,y1,x2,y2){
  var dx=x2-x1,dy=y2-y1,len=Math.sqrt(dx*dx+dy*dy);
  if(len<=0)return;
  var dash=Math.min(3/scale,len*.7),gap=Math.min(2/scale,len*.3),step=dash+gap;
  if(step<=0)return;
  for(var d=0;d<len-1e-9;d+=step){
   var e=Math.min(len,d+dash);
   line(x1+dx*d/len,y1+dy*d/len,x1+dx*e/len,y1+dy*e/len);
  }
 }
 var r,c,x,y,inset=p.isTwo?bleedSize:0;
 if(!p.isTwo){
  // Shared boundaries are drawn once, continuously across the grid.
  for(c=0;c<=p.c;c++)dashed(l+c*p.w,t,l+c*p.w,t+p.r*p.h);
  for(r=0;r<=p.r;r++)dashed(l,t+r*p.h,l+p.c*p.w,t+r*p.h);
 }else{
  for(r=0;r<p.r;r++)for(c=0;c<p.c;c++){
   x=l+c*p.w+inset;y=t+r*p.h+inset;
   dashed(x,y,x+p.finishW,y);dashed(x+p.finishW,y,x+p.finishW,y+p.finishH);
   dashed(x+p.finishW,y+p.finishH,x,y+p.finishH);dashed(x,y+p.finishH,x,y);
  }
 }
}
function draw(k){return function(){
 var g=this.graphics,sz=this.size,scale=Math.min((sz.width-18)/W,(sz.height-18)/H),x=(sz.width-W*scale)/2,y=(sz.height-H*scale)/2;
 function rect(a,b,c,e,color,stroke){
  if(c<=0||e<=0)return;
  g.newPath();g.rectPath(x+a*scale,y+b*scale,c*scale,e*scale);
  if(color)g.fillPath(g.newBrush(g.BrushType.SOLID_COLOR,color));
  if(stroke)g.strokePath(g.newPen(g.PenType.SOLID_COLOR,stroke,1));
 }
 function drawLine(a,b,c,e,pen){g.newPath();g.moveTo(x+a*scale,y+b*scale);g.lineTo(x+c*scale,y+e*scale);g.strokePath(pen);}
 g.newPath();g.rectPath(2,2,sz.width-4,sz.height-4);g.strokePath(g.newPen(g.PenType.SOLID_COLOR,k===chosen?[.12,.50,.92,1]:[.48,.48,.48,1],k===chosen?3:1));
 rect(0,0,W,H,[1,1,1,1],[.5,.5,.5,1]);if(PW<=0||PH<=0)return;
 rect(margins[3],margins[0],PW,PH,[.82,.82,.82,1],null);
 var p=plans[k];if(!p||!p.n||p.n>5000)return;
 var pos=originMM(p),l=pos[0],t=pos[1],r,c,a,bx,inset=p.isTwo?bleedSize:0;
 var fill=[.72,.75,.78,1],stroke=[.32,.32,.32,1],bleed=[.52,.69,.79,1];
 // 1. Fill layer.
 if(p.outer>0)rect(l-p.pad[3],t-p.pad[0],physicalWidth(p),physicalHeight(p),bleed,null);
 for(r=0;r<p.r;r++)for(c=0;c<p.c;c++)rect(l+c*p.w,t+r*p.h,p.w,p.h,fill,null);
 // 2. Stroke layer, a schematic of the visible stroke at the finish boundary.
 var pads=previewStrokeBands(p);
 if(pads){
  var il=Math.min(p.finishW/2,pads[3]),ir=Math.min(p.finishW/2,pads[1]),it=Math.min(p.finishH/2,pads[0]),ib=Math.min(p.finishH/2,pads[2]);
  var ol=p.isTwo?Math.min(inset,pads[3]):pads[3],or=p.isTwo?Math.min(inset,pads[1]):pads[1],ot=p.isTwo?Math.min(inset,pads[0]):pads[0],ob=p.isTwo?Math.min(inset,pads[2]):pads[2];
  for(r=0;r<p.r;r++)for(c=0;c<p.c;c++){
   a=l+c*p.w+inset;bx=t+r*p.h+inset;
   rect(a-ol,bx-ot,p.finishW+ol+or,ot+it,stroke,null);
   rect(a-ol,bx+p.finishH-ib,p.finishW+ol+or,ib+ob,stroke,null);
   rect(a-ol,bx+it,ol+il,Math.max(0,p.finishH-it-ib),stroke,null);
   rect(a+p.finishW-ir,bx+it,ir+or,Math.max(0,p.finishH-it-ib),stroke,null);
  }
 }
 // Existing print trim marks, independent of the blue finish guide.
 var mw=validMark(markField.text)?Number(markField.text):markWidth;
 var pen=g.newPen(g.PenType.SOLID_COLOR,[0,0,0,1],Math.max(.35,mw/mm*scale));
 emitMarks(p,l,-t,1,function(a,b,c,e){drawLine(a,-b,c,-e,pen);});
 // 3. Top layer: dark-blue dashed finishing lines.
 var dashPen=g.newPen(g.PenType.SOLID_COLOR,[.05,.24,.67,1],1);
 emitFinishDashes(p,l,t,scale,function(a,b,c,e){drawLine(a,b,c,e,dashPen);});
};}
for(i=0;i<2;i++){(function(k){radios[k].onClick=function(){selectPreview(k);};})(i);}
for(i=0;i<4;i++)(function(k){mf[k].onChanging=function(){if(common.value&&k===0)for(var j=1;j<4;j++)mf[j].text=mf[0].text;update();};mf[k].onChange=function(){if(!/^(?:[0-9]|1[0-5])$/.test(mf[k].text)){alert('プリント余白は0～15mmの整数で入力してください。');mf[k].active=true;}};})(i);
common.onClick=function(){for(var j=1;j<4;j++)mf[j].text=mf[0].text;update();};individual.onClick=update;
function validPaperInput(showAlert){
 var valid=paperNumber(paperW.text)&&paperNumber(paperH.text);
 if(!valid&&showAlert)alert('用紙の幅・高さは0より大きく5779.55mm以下の数値で入力してください。');
 return valid;
}
paperSelect.onChange=function(){if(syncingPaper||!paperSelect.selection)return;rememberCustom();applyPaper(true);};
paperW.onChanging=paperH.onChanging=function(){rememberCustom();update();};
paperW.onChange=paperH.onChange=function(){if(!validPaperInput(true))return;rememberCustom();update();};
userSave.onClick=function(){
 // Registration is only available for the custom entry, regardless of list order.
 if(!paperSelect.selection||paperSelect.selection.index!==papers.length)return;
 if(!validPaperInput(true))return;
 var name=prompt('登録する用紙名を入力してください。','');
 if(name===null)return;name=name.replace(/^\s+|\s+$/g,'');
 if(!name){alert('用紙名を入力してください。');return;}
 if(name.length>60||/[\r\n]/.test(name)||name==='任意サイズ'){alert('用紙名は60文字以内で、「任意サイズ」以外を入力してください。');return;}
 var w=Number(paperW.text),h=Number(paperH.text),found=-1;
 for(var j=0;j<papers.length;j++)if(papers[j].name===name){found=j;break;}
 if(found>=0&&!confirm('同じ名前の用紙があります。上書きしますか？',true))return;
 rememberCustom();
 var oldList=papers.slice(0);
 if(found>=0)papers[found]={name:name,w:w,h:h};
 else{found=papers.length;papers.push({name:name,w:w,h:h});}
 if(!commitPaperChange(found)){papers=oldList;return;}
 refreshPaper(found);
};
function openPaperReorder(){
 if(papers.length<1||!paperSelect.selection)return;
 // The dialog edits a temporary array; Cancel and the window close button leave
 // the main list and saved settings untouched.
 var selectedIndex=paperSelect.selection.index;
 var wasCustom=selectedIndex===papers.length;
 var selectedPaper=wasCustom?null:papers[selectedIndex];
 var draft=papers.slice(0),titles=[],acceptedRow=-1;
 for(var j=0;j<draft.length;j++)titles.push(paperTitle(draft[j]));
 var dlg=new Window('dialog','用紙整理');
 dlg.orientation='column';dlg.alignChildren='fill';dlg.spacing=8;dlg.margins=14;
 var row=dlg.add('group');row.orientation='row';row.alignChildren=['left','center'];row.spacing=10;
 var list=row.add('listbox',undefined,titles,{multiselect:false});
 list.preferredSize=[340,250];list.minimumSize=[340,250];
 var controls=row.add('group');controls.orientation='column';controls.alignChildren='fill';controls.spacing=6;
 var up=controls.add('button',undefined,'▲ 上へ');
 var down=controls.add('button',undefined,'▼ 下へ');
 var removeButton=controls.add('button',undefined,'削除');
 var note=dlg.add('statictext',undefined,'任意サイズは最下部固定・削除不可');
 var footer=dlg.add('group');footer.alignment='right';footer.spacing=6;
 var cancel=footer.add('button',undefined,'キャンセル',{name:'cancel'});
 var accept=footer.add('button',undefined,'OK',{name:'ok'});
 function updateButtons(){
  var k=list.selection?list.selection.index:-1;
  up.enabled=k>0;
  down.enabled=k>=0&&k<draft.length-1;
  removeButton.enabled=k>=0&&k<draft.length;
 }
 function move(delta){
  if(!list.selection)return;
  var k=list.selection.index,next=k+delta;
  if(next<0||next>=draft.length)return;
  var p=draft[k];draft[k]=draft[next];draft[next]=p;
  list.items[k].text=paperTitle(draft[k]);list.items[next].text=paperTitle(draft[next]);
  list.selection=next;
  try{if(list.revealItem)list.revealItem(next);}catch(ignore){}
  updateButtons();
 }
 list.onChange=updateButtons;
 up.onClick=function(){move(-1);};
 down.onClick=function(){move(1);};
 removeButton.onClick=function(){
  if(!list.selection)return;
  var k=list.selection.index;
  if(k<0||k>=draft.length)return;
  if(!confirm('「'+paperTitle(draft[k])+'」を削除してもよろしいですか？',true))return;
  // Deletion is provisional until OK, exactly like moving an item.
  draft.splice(k,1);
  list.remove(list.items[k]);
  if(draft.length)list.selection=Math.min(k,draft.length-1);
  updateButtons();
 };
 accept.onClick=function(){acceptedRow=list.selection?list.selection.index:-1;dlg.close(1);};
 cancel.onClick=function(){dlg.close(0);};
 dlg.defaultElement=accept;dlg.cancelElement=cancel;
 list.selection=wasCustom?0:selectedIndex;updateButtons();
 if(dlg.show()!==1)return;
 // Preserve the original main selection if it still exists. If it was deleted,
 // select the current remaining row, or the custom entry when no presets remain.
 var target=draft.length;
 if(!wasCustom){
  if(draft.length)target=acceptedRow>=0?Math.min(acceptedRow,draft.length-1):Math.min(selectedIndex,draft.length-1);
  for(j=0;j<draft.length;j++)if(draft[j]===selectedPaper){target=j;break;}
 }
 // Preserve any unfinished custom-size edit (including invalid text) on return.
 var rawW=paperW.text,rawH=paperH.text;
 rememberCustom();
 var oldList=papers;papers=draft;
 if(!commitPaperChange(target)){papers=oldList;return;}
 refreshPaper(target);
 if(wasCustom&&(paperW.text!==rawW||paperH.text!==rawH)){
  paperW.text=rawW;paperH.text=rawH;update();
 }
}
paperReorder.onClick=openPaperReorder;
markField.onChanging=ew.onChanging=eh.onChanging=function(){update();};
for(var ci=0;ci<4;ci++)channels[ci].onChanging=function(){update();};
update(true);
if(savedOrientation<0&&plans[1]&&plans[1].n>plans[0].n){chosen=1;update();}
ok.onClick=function(){
 update();
 if(!validPaperInput(true))return;
 if(PW<=0||PH<=0){alert('用紙の幅・高さには余白合計より大きい数値を入力してください。');return;}
 for(var j=0;j<4;j++){if(!validMargin(mf[j].text)){alert('プリント余白は0～15mmの整数で入力してください。');mf[common.value?0:j].active=true;return;}}
 if(!plans[chosen]||!radios[chosen].enabled){alert('面付け可能な寸法を入力してください（最大5000面）。');return;}
 if(getStrokeMode()!==2&&manualBG.value&&!manualColor()){alert('CMYKの各欄に0～100の数値を入力してください。');return;}
 if(!validMark(markField.text)){alert('トンボの太さは0.01～3.00ptで入力してください。');markField.active=true;return;}
 rememberCustom();markWidth=Number(markField.text);if(!saveSettings())return;win.close(1);
};
if(win.show()!==1)return;
chooseBleed();bg=activeBleedColor;
var p=plans[chosen];
function markRoom(p){
 return Math.min(margins[3]+(PW-physicalWidth(p))/2,margins[1]+(PW-physicalWidth(p))/2,margins[0]+(PH-physicalHeight(p))/2,margins[2]+(PH-physicalHeight(p))/2);
}
var previewMarkRoom=markRoom(p);if(previewMarkRoom<6.05&&!confirm('トンボまたは塗り足しが用紙外にはみ出す可能性があります。続行しますか？'))return;
var tw=Number(ew.text)*mm,th=Number(eh.text)*mm,oldCS=app.coordinateSystem,oldIndex=d.artboards.getActiveArtboardIndex(),layer=null,idx=-1;
// Only the copy is edited. A NoColor assignment removes visible stroke color
// without assigning to strokeWidth. Modes 2/4 retain all original strokes.
function directChildren(o){
 var out=[];for(var j=0;j<o.pageItems.length;j++)if(o.pageItems[j].parent===o)out.push(o.pageItems[j]);
 return out;
}
function stripSelected(original,copy){
 var j;
 if(original.typename==='GroupItem'){
  var op=directChildren(original),cp=directChildren(copy);
  for(j=0;j<op.length&&j<cp.length;j++)stripSelected(op[j],cp[j]);
  return;
 }
 if(original.typename==='CompoundPathItem'){
  for(j=0;j<original.pathItems.length&&j<copy.pathItems.length;j++)stripSelected(original.pathItems[j],copy.pathItems[j]);
  return;
 }
 if(!selectedAncestor(original)||original.clipping||original.guides||original.hidden)return;
 if(original.typename==='PathItem'&&configuredStroke(original)){copy.strokeColor=new NoColor();}
 else if(original.typename==='TextFrame'){
  try{var oc=original.textRange.characters,cc=copy.textRange.characters;for(j=0;j<oc.length&&j<cc.length;j++)if(configuredColor(oc[j].characterAttributes.strokeColor))cc[j].characterAttributes.strokeColor=new NoColor();}catch(e){throw new Error('選択した文字の線色を削除できません。'+e);}
 }
}
function duplicateSource(original,group,placement){
 var copy=original.duplicate(group,placement);
 var mode=getStrokeMode();if(mode===1||mode===3)stripSelected(original,copy);
 return copy;
}

try{app.coordinateSystem=CoordinateSystem.DOCUMENTCOORDINATESYSTEM;var ar=d.artboards[oldIndex].artboardRect, L=ar[0], T=ar[1], spacing=20*mm;
if(directionButtons[0].value) T=ar[1]+spacing+H*mm;
else if(directionButtons[1].value) T=ar[3]-spacing;
else if(directionButtons[2].value) L=ar[0]-spacing-W*mm;
else L=ar[2]+spacing;
var target=[L,T,L+W*mm,T-H*mm];
function overlaps(a,b){return a[0]<=b[2] && a[2]>=b[0] && a[1]>=b[3] && a[3]<=b[1];}
for(i=0;i<d.artboards.length;i++){
 if(overlaps(target,d.artboards[i].artboardRect)){alert('指定された作成領域に既存のアートボードがあります。\n新規アートボードを作成せず、処理を終了します。');return;}
}
// Include locked and hidden artwork; visibleBounds includes stroke widths.
for(i=0;i<d.pageItems.length;i++){
 var existing=d.pageItems[i];
 if(existing.typename==='PathItem' && existing.guides)continue;
 var bounds=existing.visibleBounds;
 if(!bounds || bounds.length!==4)throw new Error('既存アートワークの範囲を確認できません。');
 if(overlaps(target,bounds)){alert('指定された作成領域に既存のアートワークがあります。\n新規アートボードを作成せず、処理を終了します。');return;}
}
idx=d.artboards.length;var ab=d.artboards.add(target);ab.name='訂正タック '+p.n+'面';layer=d.layers.add();layer.name='訂正タック '+p.n+'面';var art=layer.groupItems.add();art.name='面付け';var master=art.groupItems.add();var finishRef=null;if(p.isTwo){
// Duplicate in document stacking order (front to back), then place mask above all copies.
var ordered=orderedCandidates(src.concat(extra));
for(i=0;i<ordered.length;i++)duplicateSource(ordered[i],master,ElementPlacement.PLACEATEND);
var sx=tw/(ow*mm),sy=th/(oh*mm);
// Transform artwork around original finish center, then create exact 3 mm mask.
var centerX=(b[0]+b[2])/2,centerY=(b[1]+b[3])/2, before=master.geometricBounds;
master.resize(sx*100,sy*100,true,true,true,true,100,Transformation.CENTER);
var after=master.geometricBounds;master.translate(centerX+(before[0]-centerX)*sx-after[0],centerY+(before[1]-centerY)*sy-after[1]);
if(bg){var fill=master.pathItems.rectangle(centerY+th/2+3*mm,centerX-tw/2-3*mm,tw+6*mm,th+6*mm);fill.name='個別背景塗り足し 3mm';fill.stroked=false;fill.filled=true;fill.fillColor=bg;fill.zOrder(ZOrderMethod.SENDTOBACK);}
var mask=master.pathItems.rectangle(centerY+th/2+3*mm,centerX-tw/2-3*mm,tw+6*mm,th+6*mm);mask.filled=false;mask.stroked=false;mask.zOrder(ZOrderMethod.BRINGTOFRONT);mask.clipping=true;master.clipped=true;
 }else{
 var oneOrdered=oneCutCandidates();
 for(i=0;i<oneOrdered.length;i++)duplicateSource(oneOrdered[i],master,ElementPlacement.PLACEATEND);
 var sx1=tw/(ow*mm),sy1=th/(oh*mm),cx1=(b[0]+b[2])/2,cy1=(b[1]+b[3])/2;
 var gb=master.geometricBounds;
 master.resize(sx1*100,sy1*100,true,true,true,true,100,Transformation.CENTER);
 var ga=master.geometricBounds;
 master.translate(cx1+(gb[0]-cx1)*sx1-ga[0],cy1+(gb[1]-cy1)*sy1-ga[1]);
 // A white object beyond the finish must not enlarge a one-cut cell.
 var finished=master.geometricBounds;
 var vb1=master.visibleBounds;
 var targetFinish=[cx1-tw/2,cy1+th/2,cx1+tw/2,cy1-th/2];
 var exceeds=false;
 for(var n1=0;n1<4;n1++)if(Math.abs(finished[n1]-targetFinish[n1])>.03)exceeds=true;
 if(vb1[0]<targetFinish[0]-.03||vb1[1]>targetFinish[1]+.03||vb1[2]>targetFinish[2]+.03||vb1[3]<targetFinish[3]-.03)exceeds=true;
 if(p.keepStroke){finishRef=targetFinish;}
 else if(exceeds||p.outer>0||p.strokeMode===1){
  var oneMask=master.pathItems.rectangle(targetFinish[1],targetFinish[0],tw,th);
  oneMask.filled=false;oneMask.stroked=false;oneMask.zOrder(ZOrderMethod.BRINGTOFRONT);oneMask.clipping=true;master.clipped=true;
 }
}
// The finish reference follows the transformed group independently from visible ink.
function finishOffset(finish,geo,rotated){
 if(rotated)return [geo[1]-finish[1],finish[2]-geo[2]];
 return [finish[0]-geo[0],finish[1]-geo[1]];
}
var offset=finishRef?finishOffset(finishRef,master.geometricBounds,chosen===1):[0,0];
if(chosen)master.rotate(90);
if(p.keepStroke){
 // Measure actual transformed bounds before laying out. Preview is exact for
 // the original size; complex scaled effects can differ. Never silently reduce count.
 var mgeo=master.geometricBounds,mvis=master.visibleBounds,fx=mgeo[0]+offset[0],fy=mgeo[1]+offset[1];
 var actual=[Math.max(0,mvis[1]-fy)/mm,Math.max(0,mvis[2]-(fx+p.w*mm))/mm,Math.max(0,(fy-p.h*mm)-mvis[3])/mm,Math.max(0,fx-mvis[0])/mm];
 p.pad=actual;
 if(physicalWidth(p)>PW+0.001||physicalHeight(p)>PH+0.001)throw new Error('拡大縮小後の線・アートワークの外寸がプリント領域を超えます。サイズまたは余白を調整してください。');
 if(previewMarkRoom>=6.05&&markRoom(p)<6.05&&!confirm('変形後のトンボ領域が不足しています。続行しますか？'))throw new Error('処理をキャンセルしました。');
}
var pos=originMM(p),x0=L+pos[0]*mm,y0=T-pos[1]*mm;
for(var r=0;r<p.r;r++)for(var c=0;c<p.c;c++){
 var obj=master.duplicate(art,ElementPlacement.PLACEATEND),bb=obj.geometricBounds;
 if(!p.keepStroke&&obj.clipped){for(var j=0;j<obj.pathItems.length;j++)if(obj.pathItems[j].clipping){bb=obj.pathItems[j].geometricBounds;break;}}
 // Adjacent strokes intentionally overlap; the geometry reference, not the
 // visible bounds, advances by the finish width/height.
 obj.translate(x0+c*p.w*mm-bb[0]-offset[0],y0-r*p.h*mm-bb[1]-offset[1]);
}
master.remove();
if(p.outer>0&&bg){
 var outside=art.groupItems.add();outside.name='外周塗り足し 3mm';
 var strips=outsideRects(p,x0,y0,mm);
 for(var si1=0;si1<strips.length;si1++){
  var sr=strips[si1],fillStrip=outside.pathItems.rectangle(sr[0],sr[1],sr[2],sr[3]);
  fillStrip.stroked=false;fillStrip.filled=true;fillStrip.fillColor=bg;
 }
 outside.zOrder(ZOrderMethod.SENDTOBACK);
}
var marks=layer.groupItems.add();marks.name='断裁トンボ';var black;if(d.documentColorSpace===DocumentColorSpace.CMYK){black=new CMYKColor();black.black=100;}else{black=new RGBColor();black.red=black.green=black.blue=0;}
function line(x,y,u,v){var z=marks.pathItems.add();z.setEntirePath([[x,y],[u,v]]);z.filled=false;z.stroked=true;z.strokeColor=black;z.strokeWidth=markWidth;}
emitMarks(p,x0,y0,mm,line);
d.artboards.setActiveArtboardIndex(idx);d.selection=null;app.redraw();alert(p.n+'面の面付けが完了しました。\n'+bleedLabel(p));
}catch(e){try{if(layer)layer.remove();if(idx>=0&&d.artboards.length>idx)d.artboards[idx].remove();d.artboards.setActiveArtboardIndex(oldIndex);}catch(ignore){}alert('面付けを中止しました。\n'+e);}finally{app.coordinateSystem=oldCS;}
})();
