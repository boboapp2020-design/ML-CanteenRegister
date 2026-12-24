/* ไอคอน 3D: Microsoft Fluent Emoji (MIT) github.com/microsoft/fluentui-emoji · ไฟล์จาก github.com/lobehub/fluent-emoji
   แทนอีโมจิของเครื่องด้วยรูปใน icons.webp ให้ทุกมือถือเห็นเหมือนกัน ถ้าโหลดรูปไม่ได้จะใช้อีโมจิของเครื่องตามเดิม */
(function(){
var K="2600 2601 2699 2705 2728 2754 2764 2795 1f37d 1f319 1f963 1f35b 1f35c 1f364 1f357 1f372 1f373 1f35a 1f50d 1f449 1f4f2 1f4e4 1f64f 270b 1f4c5 23f0 26a0 23f3 1f510 1f4dd 1f4ac 1f514 1f4a1 1f615 1f464 1f477 1f3ae 1f3d6 1f4e1 1f511 1f4ca 1f4cb 1f465 1f9fe 1f9f9 1f5d1 1f4cc 23f1 270f 1f512 1f4ce 1f4f7 1f4c8 1f389 1f504 1f7e2 1f4f4 1f4be 1f6ab 1f4c1 1f4da 1f60b 1f371 2b50 1f552 1f4d6 1f4f1 1f3c6 1f381 1f947 1f948 1f949 1f446 1f494 1f525 1f9f2 1f6e1 1f4a5 1f528 1f500 1f469-1f3fd 1f468-1f3fd 1f451 1f507 1f50a 1f3b5 1f475-1f3fd 1f477-1f3fd 1f467-1f3fd 1f474-1f3fd 1f46e-1f3fd 1f466-1f3fd 1f9d5-1f3fd 1f468-1f3fd-200d-1f33e".split(' '),N=10,ix={};K.forEach(function(k,i){ix[k]=i;});
var RE=/\p{Extended_Pictographic}(?:\uFE0F|\u200D\p{Extended_Pictographic}\uFE0F?|\p{Emoji_Modifier})*/gu,T1=/\p{Extended_Pictographic}/u;
var SK={SCRIPT:1,STYLE:1,TEXTAREA:1,OPTION:1,TITLE:1,'X-I':1};
function one(n){var p=n.parentNode,s=n.data;if(!p||SK[p.nodeName]||!T1.test(s))return;var f=null,l=0,m;RE.lastIndex=0;
 while((m=RE.exec(s))){var i=ix[Array.from(m[0]).map(function(c){return c.codePointAt(0).toString(16);}).filter(function(x){return x!=='fe0f';}).join('-')];if(i===undefined)continue;
  f=f||document.createDocumentFragment();if(m.index>l)f.append(s.slice(l,m.index));var e=document.createElement('x-i');e.className='em';e.setAttribute('role','img');e.setAttribute('aria-label',m[0]);
  e.style.backgroundPosition=(i%N)*100/(N-1)+'% '+Math.floor(i/N)*100/(N-1)+'%';f.append(e);l=m.index+m[0].length;}
 if(f){if(l<s.length)f.append(s.slice(l));p.replaceChild(f,n);}}
function all(r){if(r.nodeType===3)return one(r);if(r.nodeType!==1||SK[r.nodeName])return;var w=document.createTreeWalker(r,4),a=[];while(w.nextNode())a.push(w.currentNode);a.forEach(one);}
var im=new Image();im.onload=function(){all(document.body);new MutationObserver(function(ms){ms.forEach(function(m){if(m.type==='characterData')one(m.target);else m.addedNodes.forEach(all);});}).observe(document.body,{childList:true,subtree:true,characterData:true});};im.src='icons.webp';
})();
