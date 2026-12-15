#target illustrator
(function(){
var mm=72/25.4, W=210,H=297,PW=190,PH=277;
if(!app.documents.length){alert('ドキュメントを開いてください。');return;}
var d=app.activeDocument,s=d.selection;
if(!s || !s.length || s.typename==='TextRange'){alert('アートワークを選択してください。');return;}
var src=[], b=null,i;
for(i=0;i<s.length;i++){if(!s[i].geometricBounds || !s[i].duplicate){alert('オブジェクト選択で実行してください。');return;}src.push(s[i]);var q=s[i].geometricBounds;b=b?[Math.min(b[0],q[0]),Math.max(b[1],q[1]),Math.max(b[2],q[2]),Math.min(b[3],q[3])]:q.slice(0);}
var ow=(b[2]-b[0])/mm,oh=(b[1]-b[3])/mm;if(ow<=0||oh<=0){alert('幅と高さが必要です。');return;}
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
 var f=item.fillColor;return /^(CMYKColor|RGBColor|GrayColor|SpotColor|LabColor)$/.test(f.typename)?f:null;
}
var margins=[10,10,10,10], bleedSize=3, extra=[], two=false;
var prefs=new File(Folder.userData.fsName+'/TackImposition_margins.txt'), savedCommon=true, markWidth=0.25;
var markPrefs=new File(Folder.userData.fsName+'/TackImposition_markWidth.txt');
function validMark(t){return /^(?:\d+(?:\.\d+)?|\.\d+)$/.test(t)&&Number(t)>=0.01&&Number(t)<=3;}
try{if(markPrefs.exists&&markPrefs.open('r')){var mt=markPrefs.read();markPrefs.close();if(validMark(mt))markWidth=Number(mt);}}catch(ignore){}
function saveMark(){try{if(!markPrefs.open('w'))throw new Error('設定ファイルを開けません');markPrefs.write(String(markWidth));markPrefs.close();}catch(e){alert('トンボの太さを保存できませんでした。\n'+e);}}
try{if(prefs.exists&&prefs.open('r')){var pv=prefs.read().split(',');prefs.close();if(/^[01]$/.test(pv[0])&&pv.length===5){var good=true;for(var pi=1;pi<5;pi++)if(!/^(?:[0-9]|1[0-5])$/.test(pv[pi]))good=false;if(good){savedCommon=pv[0]==='1';for(pi=0;pi<4;pi++)margins[pi]=Number(pv[pi+1]);if(savedCommon)for(pi=1;pi<4;pi++)margins[pi]=margins[0];}}}}catch(ignore){}
function saveMargins(){try{if(!prefs.open('w'))throw new Error('設定ファイルを開けません');prefs.write((common.value?'1':'0')+','+margins.join(','));prefs.close();}catch(e){alert('余白設定を保存できませんでした。\n'+e);}}
function intersects(a,z){return a[0]<z[2]&&a[2]>z[0]&&a[1]>z[3]&&a[3]<z[1];}
function selectedAncestor(o){while(o&&o.typename!=='Document'){for(var j=0;j<src.length;j++)if(o===src[j])return true;o=o.parent;}return false;}
function usable(o){while(o&&o.typename!=='Document'){if(o.hidden||o.locked||o.visible===false)return false;o=o.parent;}return true;}
var expanded=[b[0]-3*mm,b[1]+3*mm,b[2]+3*mm,b[3]-3*mm];
for(i=0;i<d.pageItems.length;i++){var o=d.pageItems[i];if(selectedAncestor(o)||!usable(o)||o.parent.typename!=='Layer'||o.guides)continue;var a=o.geometricBounds;if(intersects(a,expanded)){extra.push(o);if(!(o.typename==='PathItem'&&!o.filled&&!o.stroked)&&intersects(a,b)&&(a[0]<b[0]-.01||a[1]>b[1]+.01||a[2]>b[2]+.01||a[3]<b[3]-.01))two=true;}}
var existingBleed=two, bg=null;for(i=src.length-1;i>=0&&!bg;i--)bg=background(src[i]);
// Also find a coincident background behind a selected unfilled finish frame.
for(i=extra.length-1;i>=0&&!bg;i--)bg=background(extra[i]);
function isWhite(f){if(!f)return false;switch(f.typename){case 'CMYKColor':return f.cyan===0&&f.magenta===0&&f.yellow===0&&f.black===0;case 'RGBColor':return f.red===255&&f.green===255&&f.blue===255;case 'GrayColor':return f.gray===0;case 'LabColor':return f.l===100&&f.a===0&&f.b===0;}return false;}
var autoColor=bg;if(!existingBleed&&isWhite(autoColor))autoColor=null;bg=autoColor;two=existingBleed||!!bg;
var orientationPrefs=new File(Folder.userData.fsName+'/TackImposition_orientation.txt'), savedOrientation=-1;
try{if(orientationPrefs.exists&&orientationPrefs.open('r')){var ot=orientationPrefs.read();orientationPrefs.close();if(/^[01]$/.test(ot))savedOrientation=Number(ot);}}catch(ignore){}
function saveOrientation(){try{if(!orientationPrefs.open('w'))throw new Error('設定ファイルを開けません');orientationPrefs.write(String(chosen));orientationPrefs.close();}catch(e){alert('面付け方向を保存できませんでした。\n'+e);}}
var win=new Window('dialog','Imposition b1.00');win.orientation='column';win.alignChildren='fill';
var fields=win.add('group');fields.add('statictext',undefined,'横 mm');var ew=fields.add('edittext',undefined,ow.toFixed(3));ew.characters=9;fields.add('statictext',undefined,'縦 mm');var eh=fields.add('edittext',undefined,oh.toFixed(3));eh.characters=9;
var mp=win.add('panel',undefined,'プリント余白設定（0～15mm・整数）');mp.orientation='column';mp.alignChildren='center';
var modesM=mp.add('group'), common=modesM.add('radiobutton',undefined,'4辺共通'), individual=modesM.add('radiobutton',undefined,'4辺個別');common.value=savedCommon;individual.value=!savedCommon;
var mf=[];function marginField(parent,k,label){var g=parent.add('group');g.add('statictext',undefined,label);mf[k]=g.add('edittext',undefined,String(margins[k]));mf[k].characters=3;g.add('statictext',undefined,'mm');}
marginField(mp,0,'上');var middle=mp.add('group');marginField(middle,3,'左');middle.add('statictext',undefined,'A4 210 × 297');marginField(middle,1,'右');marginField(mp,2,'下');
var reset=mp.add('button',undefined,'初期値に戻す');var printLabel=mp.add('statictext',undefined,'プリントサイズ 190 × 277 mm');
var modeLabel=win.add('statictext',undefined,two?'既存塗り足し検出：2本裁（各3mm）':'1本裁');

var opts=win.add('group'), panels=[], radios=[], labels=[], plans=[], chosen=savedOrientation===1?1:0;
for(i=0;i<2;i++){var col=opts.add('group');col.orientation='column';radios[i]=col.add('radiobutton',undefined,i?'90度回転':'通常配置');panels[i]=col.add('panel');panels[i].preferredSize=[210,297];labels[i]=col.add('statictext',undefined,' ',{multiline:true});labels[i].preferredSize=[210,44];}
var note=win.add('statictext',undefined,'サイズ変更時は複製を指定寸法に拡大縮小します。原稿は変更しません。');
var bleedRow=win.add('panel',undefined,'背景色の設定（塗り足し 3mm）');bleedRow.orientation='column';bleedRow.alignChildren='left';
var modes=bleedRow.add('group');var autoBG=modes.add('radiobutton',undefined,'自動検出');var manualBG=modes.add('radiobutton',undefined,'CMYK手入力');autoBG.value=true;
bleedRow.add('statictext',undefined,bg?'背景色検出済み':'背景色未検出（自動検出では塗り足しなし）');
var inputs=bleedRow.add('group'), channels=[], names=['C','M','Y','K'];
for(var si=0;si<4;si++){inputs.add('statictext',undefined,names[si]);channels[si]=inputs.add('edittext',undefined,'');channels[si].characters=5;inputs.add('statictext',undefined,'%');}
inputs.enabled=false;
autoBG.onClick=function(){inputs.enabled=false;update();};manualBG.onClick=function(){inputs.enabled=true;update();};

function manualColor(){var values=[];for(var j=0;j<4;j++){var t=channels[j].text;if(!/^\s*(?:\d+(?:\.\d*)?|\.\d+)\s*$/.test(t)||!isFinite(Number(t))||Number(t)<0||Number(t)>100)return null;values.push(Number(t));}var color=new CMYKColor();color.cyan=values[0];color.magenta=values[1];color.yellow=values[2];color.black=values[3];return color;}
var markPanel=win.add('panel',undefined,'トンボ設定');markPanel.orientation='row';markPanel.add('statictext',undefined,'トンボの太さ');var markField=markPanel.add('edittext',undefined,String(markWidth));markField.characters=6;markPanel.add('statictext',undefined,'pt（0.01～3.00）');
var positionPanel=win.add('panel',undefined,'新規アートボードの作成位置');
positionPanel.orientation='row';
var directions=['上','下','左','右'], directionButtons=[];
for(var di=0;di<4;di++)directionButtons[di]=positionPanel.add('radiobutton',undefined,directions[di]);
directionButtons[3].value=true;
var buttons=win.add('group');buttons.alignment='right';var ok=buttons.add('button',undefined,'面付け実行',{name:'ok'});buttons.add('button',undefined,'キャンセル',{name:'cancel'});
function plan(w,h){if(two){w+=6;h+=6;}var c=Math.floor((PW+1e-8)/w),r=Math.floor((PH+1e-8)/h);return {w:w,h:h,c:c,r:r,n:c*r};}
function update(){two=existingBleed||!!autoColor||manualBG.value;modeLabel.text=two?'2本裁（各面3mm塗り足し）':'1本裁';var mv=true;for(var j=0;j<4;j++){if(!/^(?:[0-9]|1[0-5])$/.test(mf[j].text))mv=false;else margins[j]=Number(mf[j].text);mf[j].enabled=!common.value||j===0;}PW=W-margins[1]-margins[3];PH=H-margins[0]-margins[2];printLabel.text=mv?'プリントサイズ '+PW+' × '+PH+' mm':'余白は0～15の整数を入力してください';var w=Number(ew.text),h=Number(eh.text),valid=mv&&isFinite(w)&&isFinite(h)&&w>0&&h>0;plans=valid?[plan(w,h),plan(h,w)]:[];for(var k=0;k<2;k++){var p=plans[k];labels[k].text=p?p.c+' 列 × '+p.r+' 段 = '+p.n+' 面\n'+(p.c*p.w).toFixed(2)+' × '+(p.r*p.h).toFixed(2)+' mm':'寸法を入力してください';radios[k].enabled=!!(p&&p.n>0&&p.n<=5000);}if(!radios[chosen].enabled)chosen=1-chosen;radios[0].value=chosen===0;radios[1].value=chosen===1;ok.enabled=!mv||radios[chosen].enabled;if(win.visible){for(var j=0;j<2;j++){panels[j].visible=false;panels[j].visible=true;}win.update();}}
function emitMarks(p,x0,y0,mm,line){var c,r,j;
var x1=x0+p.c*p.w*mm,y1=y0-p.r*p.h*mm,gap=1*mm,len=5*mm,off=3*mm;
if(two){for(c=0;c<p.c;c++){for(var side=0;side<2;side++){var x=x0+(c*p.w+(side?p.w-3:3))*mm;line(x,y0+gap,x,y0+gap+len);line(x,y1-gap,x,y1-gap-len);}}for(r=0;r<p.r;r++){for(var side=0;side<2;side++){var y=y0-(r*p.h+(side?p.h-3:3))*mm;line(x0-gap,y,x0-gap-len,y);line(x1+gap,y,x1+gap+len,y);}}}else{for(c=0;c<=p.c;c++){var x=x0+c*p.w*mm;line(x,y0+gap,x,y0+gap+len);line(x,y1-gap,x,y1-gap-len);}for(r=0;r<=p.r;r++){var y=y0-r*p.h*mm;line(x0-gap,y,x0-gap-len,y);line(x1+gap,y,x1+gap+len,y);}
// Double corner marks, with 3 mm offset, and center marks.
for(var a=0;a<2;a++)for(var j=0;j<2;j++){var xx=a?x1:x0,yy=j?y1:y0,dx=a?1:-1,dy=j?-1:1;line(xx+dx*off,yy,xx+dx*off,yy+dy*(gap+len));line(xx,yy+dy*off,xx+dx*(gap+len),yy+dy*off);}
}
var cx=(x0+x1)/2,cy=(y0+y1)/2;for(j=0;j<2;j++){var yy=j?y1-gap-3*mm:y0+gap+3*mm;line(cx-4*mm,yy,cx+4*mm,yy);line(cx,yy-2*mm,cx,yy+2*mm);var xx=j?x1+gap+3*mm:x0-gap-3*mm;line(xx,cy-4*mm,xx,cy+4*mm);line(xx-2*mm,cy,xx+2*mm,cy);}
}
function draw(k){return function(){var g=this.graphics,sz=this.size,scale=Math.min((sz.width-8)/W,(sz.height-8)/H),x=(sz.width-W*scale)/2,y=(sz.height-H*scale)/2;function rect(a,b,c,e,color,stroke){g.newPath();g.rectPath(x+a*scale,y+b*scale,c*scale,e*scale);if(color)g.fillPath(g.newBrush(g.BrushType.SOLID_COLOR,color));if(stroke)g.strokePath(g.newPen(g.PenType.SOLID_COLOR,stroke,1));}rect(0,0,W,H,[1,1,1,1],[.5,.5,.5,1]);rect(margins[3],margins[0],PW,PH,[.82,.82,.82,1],null);var p=plans[k];if(!p||!p.n||p.n>5000)return;var l=margins[3]+(PW-p.c*p.w)/2,t=margins[0]+(PH-p.r*p.h)/2;for(var r=0;r<p.r;r++)for(var c=0;c<p.c;c++){rect(l+c*p.w,t+r*p.h,p.w,p.h,[.72,.75,.78,1],null);var inset=two?3:0;rect(l+c*p.w+inset,t+r*p.h+inset,p.w-2*inset,p.h-2*inset,null,[.2,.2,.2,1]);}var mw=validMark(markField.text)?Number(markField.text):markWidth;var pen=g.newPen(g.PenType.SOLID_COLOR,[0,0,0,1],Math.max(.35,mw/mm*scale));emitMarks(p,l,-t,1,function(a,b,c,e){g.newPath();g.moveTo(x+a*scale,y-b*scale);g.lineTo(x+c*scale,y-e*scale);g.strokePath(pen);});};}
for(i=0;i<2;i++){panels[i].onDraw=draw(i);(function(k){radios[k].onClick=function(){chosen=k;update();};})(i);}
for(i=0;i<4;i++)(function(k){mf[k].onChanging=function(){if(common.value&&k===0)for(var j=1;j<4;j++)mf[j].text=mf[0].text;update();};mf[k].onChange=function(){if(!/^(?:[0-9]|1[0-5])$/.test(mf[k].text)){alert('プリント余白は0～15mmの整数で入力してください。');mf[k].active=true;}};})(i);
common.onClick=function(){for(var j=1;j<4;j++)mf[j].text=mf[0].text;update();};individual.onClick=update;reset.onClick=function(){for(var j=0;j<4;j++)mf[j].text='10';update();};
markField.onChanging=update;ew.onChanging=eh.onChanging=update;update();if(savedOrientation<0&&plans[1]&&plans[1].n>plans[0].n){chosen=1;update();}ok.onClick=function(){for(var j=0;j<4;j++){if(!/^(?:[0-9]|1[0-5])$/.test(mf[j].text)){alert('プリント余白は0～15mmの整数で入力してください。');mf[common.value?0:j].active=true;return;}}if(!plans[chosen]||!radios[chosen].enabled){alert('面付け可能な寸法を入力してください。');return;}if(manualBG.value&&!manualColor()){alert('CMYKの各欄に0～100の数値を入力してください。');return;}if(!validMark(markField.text)){alert('トンボの太さは0.01～3.00ptで入力してください。');markField.active=true;return;}markWidth=Number(markField.text);win.close(1);};if(win.show()!==1)return;
saveMargins();saveMark();saveOrientation();bg=manualBG.value?manualColor():autoColor;
var p=plans[chosen];var leftSpace=margins[3]+(PW-p.c*p.w)/2,rightSpace=margins[1]+(PW-p.c*p.w)/2,topSpace=margins[0]+(PH-p.r*p.h)/2,bottomSpace=margins[2]+(PH-p.r*p.h)/2;if(Math.min(leftSpace,rightSpace,topSpace,bottomSpace)<6.05&&!confirm('トンボまたは塗り足しが用紙外にはみ出す可能性があります。続行しますか？'))return;
var tw=Number(ew.text)*mm,th=Number(eh.text)*mm,oldCS=app.coordinateSystem,oldIndex=d.artboards.getActiveArtboardIndex(),layer=null,idx=-1;
// Only explicitly selected finish-size paths are stripped; never strip other artwork by size alone.
function isFinish(item){var a=item.geometricBounds;return Math.abs(a[0]-b[0])<.03&&Math.abs(a[1]-b[1])<.03&&Math.abs(a[2]-b[2])<.03&&Math.abs(a[3]-b[3])<.03;}
function stripSelected(original,copy){
 if(original.typename==='PathItem'&&!original.clipping&&isFinish(original)){copy.stroked=false;copy.strokeColor=new NoColor();}
 else if(original.typename==='CompoundPathItem'&&isFinish(original)){for(var j=0;j<copy.pathItems.length;j++){copy.pathItems[j].stroked=false;copy.pathItems[j].strokeColor=new NoColor();}}
}
function duplicateSource(original,group,placement){var copy=original.duplicate(group,placement);for(var j=0;j<src.length;j++)if(original===src[j]){stripSelected(original,copy);break;}return copy;}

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
idx=d.artboards.length;var ab=d.artboards.add(target);ab.name='訂正タック '+p.n+'面';layer=d.layers.add();layer.name='訂正タック '+p.n+'面';var art=layer.groupItems.add();art.name='面付け';var master=art.groupItems.add();if(two){
// Duplicate in document stacking order (front to back), then place mask above all copies.
var candidates=src.concat(extra), ordered=[];for(i=0;i<d.pageItems.length;i++){for(var j=0;j<candidates.length;j++)if(d.pageItems[i]===candidates[j]){ordered.push(candidates[j]);break;}}
for(i=0;i<ordered.length;i++)duplicateSource(ordered[i],master,ElementPlacement.PLACEATEND);
var sx=tw/(ow*mm),sy=th/(oh*mm);
// Transform artwork around original finish center, then create exact 3 mm mask.
var centerX=(b[0]+b[2])/2,centerY=(b[1]+b[3])/2, before=master.geometricBounds;
master.resize(sx*100,sy*100,true,true,true,true,100,Transformation.CENTER);
var after=master.geometricBounds;master.translate(centerX+(before[0]-centerX)*sx-after[0],centerY+(before[1]-centerY)*sy-after[1]);
if(bg){var fill=master.pathItems.rectangle(centerY+th/2+3*mm,centerX-tw/2-3*mm,tw+6*mm,th+6*mm);fill.name='個別背景塗り足し 3mm';fill.stroked=false;fill.filled=true;fill.fillColor=bg;fill.zOrder(ZOrderMethod.SENDTOBACK);}
var mask=master.pathItems.rectangle(centerY+th/2+3*mm,centerX-tw/2-3*mm,tw+6*mm,th+6*mm);mask.filled=false;mask.stroked=false;mask.zOrder(ZOrderMethod.BRINGTOFRONT);mask.clipping=true;master.clipped=true;
}else{var oneCandidates=src.slice(0);for(i=0;i<extra.length;i++)if(intersects(extra[i].geometricBounds,b))oneCandidates.push(extra[i]);var oneOrdered=[];for(i=0;i<d.pageItems.length;i++){for(var j=0;j<oneCandidates.length;j++)if(d.pageItems[i]===oneCandidates[j]){oneOrdered.push(oneCandidates[j]);break;}}for(i=0;i<oneOrdered.length;i++)duplicateSource(oneOrdered[i],master,ElementPlacement.PLACEATEND);var gb=master.geometricBounds;master.resize(100*tw/(gb[2]-gb[0]),100*th/(gb[1]-gb[3]),true,true,true,true,100,Transformation.CENTER);}
if(chosen)master.rotate(90);
var x0=L+(margins[3]+(PW-p.c*p.w)/2)*mm,y0=T-(margins[0]+(PH-p.r*p.h)/2)*mm;
for(var r=0;r<p.r;r++)for(var c=0;c<p.c;c++){var obj=master.duplicate(art,ElementPlacement.PLACEATEND),bb=two?obj.pathItems[0].geometricBounds:obj.geometricBounds;if(two){for(var j=0;j<obj.pathItems.length;j++)if(obj.pathItems[j].clipping){bb=obj.pathItems[j].geometricBounds;break;}}obj.translate(x0+c*p.w*mm-bb[0],y0-r*p.h*mm-bb[1]);}master.remove();var marks=layer.groupItems.add();marks.name='断裁トンボ';var black;if(d.documentColorSpace===DocumentColorSpace.CMYK){black=new CMYKColor();black.black=100;}else{black=new RGBColor();black.red=black.green=black.blue=0;}
function line(x,y,u,v){var z=marks.pathItems.add();z.setEntirePath([[x,y],[u,v]]);z.filled=false;z.stroked=true;z.strokeColor=black;z.strokeWidth=markWidth;}
emitMarks(p,x0,y0,mm,line);
d.artboards.setActiveArtboardIndex(idx);d.selection=null;app.redraw();alert(p.n+'面の面付けが完了しました。\n'+(two?'2本裁：各面3mm塗り足し':bg?'背景塗り足し：3mm':'背景塗り足し：なし（単色の背景矩形を検出せず）'));
}catch(e){try{if(layer)layer.remove();if(idx>=0&&d.artboards.length>idx)d.artboards[idx].remove();d.artboards.setActiveArtboardIndex(oldIndex);}catch(ignore){}alert('面付けを中止しました。\n'+e);}finally{app.coordinateSystem=oldCS;}
})();