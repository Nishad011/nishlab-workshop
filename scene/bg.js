/* Background 3D: a NISHLAB model is first an AutoCAD-style line drawing, then a sweep turns it into a SolidWorks-style solid, and back.
   Use: <div id="stage" data-model="shock"></div> inside .hero3d. If 3D is not available the page simply keeps its drafting grid. */
(function(){
"use strict";
var stage=document.getElementById("stage"),host=stage&&stage.closest(".hero3d");
if(!host)return;
var POSE={shock:{fit:1.28,tilt:-.42,wide:-1.02,tall:.98,yaw:.55,swing:.55,pitch:.3},engine:{fit:1.12,wfit:.8,tilt:0,wide:0,tall:0,yaw:.6,swing:.75,pitch:.42}}[stage.dataset.model],tilt=0;
var still=matchMedia("(prefers-reduced-motion:reduce)").matches,R;
/* 3D switched off in this browser: show the same model as a transparent looping video, or a picture where that cannot play */
function flat(){
  var base="/scene/"+stage.dataset.model,v=document.createElement("video"),img=function(){v.remove();var i=new Image();i.alt="";i.src=base+".webp";i.className="flat";stage.appendChild(i)};
  if(still||!v.canPlayType('video/webm; codecs="vp9"')||/^((?!chrome|android).)*safari/i.test(navigator.userAgent))return img();
  v.muted=v.loop=v.autoplay=v.playsInline=true;v.setAttribute("muted","");v.className="flat";v.onerror=img;v.src=base+".webm?2";stage.appendChild(v);
  var p=v.play();if(p)p.catch(function(){});
}
if(!window.THREE)return flat();
try{R=new THREE.WebGLRenderer({antialias:true,alpha:true,powerPreference:"low-power"})}catch(e){return flat()}
var cv=R.domElement;
cv.className="scene";cv.setAttribute("aria-hidden","true");host.insertBefore(cv,host.firstChild);
R.outputEncoding=THREE.sRGBEncoding;R.toneMapping=THREE.ACESFilmicToneMapping;R.toneMappingExposure=1.05;R.localClippingEnabled=true;
var S=new THREE.Scene(),C=new THREE.PerspectiveCamera(26,1,.1,100),spin=new THREE.Group(),lean=new THREE.Group();
lean.add(spin);S.add(lean);C.position.z=10;

/* studio reflections: dark room, three softboxes */
(function(){
  var E=new THREE.Scene(),box=new THREE.BoxGeometry(1,1,1);
  function b(c,i,x,y,z,sx,sy,sz){var m=new THREE.Mesh(box,new THREE.MeshBasicMaterial({color:new THREE.Color(c).multiplyScalar(i)}));m.position.set(x,y,z);m.scale.set(sx,sy,sz);E.add(m)}
  var room=new THREE.Mesh(box,new THREE.MeshBasicMaterial({color:0x2a3138,side:THREE.BackSide}));room.scale.set(20,20,20);E.add(room);
  b(0xffffff,9,-5,6,4,6,.2,5);b(0xdfe9f5,6,8,1,3,.2,6,5);b(0xffc9a0,4,0,-1,-8,9,2,.2);
  var p=new THREE.PMREMGenerator(R);S.environment=p.fromScene(E,.03).texture;p.dispose();
})();
var key=new THREE.DirectionalLight(0xffffff,1.1);key.position.set(-3,5,6);S.add(key);

var cutSolid=new THREE.Plane(new THREE.Vector3(-1,0,0),0),cutLine=new THREE.Plane(new THREE.Vector3(1,0,0),0),half=1,ready=false;
function build(buf){
  var d=new DataView(buf),o=8,n=d.getUint32(4,true),parts=[],box=new THREE.Box3();
  while(n--){
    var c=new THREE.Color(d.getFloat32(o,true),d.getFloat32(o+4,true),d.getFloat32(o+8,true)),nv=d.getUint32(o+12,true),nt=d.getUint32(o+16,true);o+=20;
    var g=new THREE.BufferGeometry();g.setAttribute("position",new THREE.BufferAttribute(new Float32Array(buf,o,nv*3),3));o+=nv*12;
    g.setIndex(new THREE.BufferAttribute(new Uint32Array(buf,o,nt*3),1));o+=nt*12;g.computeVertexNormals();g.computeBoundingBox();box.union(g.boundingBox);parts.push([g,c]);
  }
  var mid=box.getCenter(new THREE.Vector3()),size=box.getSize(new THREE.Vector3()),k=1/Math.max(size.x,size.y,size.z),m=new THREE.Group();
  parts.forEach(function(p){
    var hot=p[1].r>.8&&p[1].b<.4,dark=Math.max(p[1].r,p[1].g,p[1].b)<.3;
    m.add(new THREE.Mesh(p[0],new THREE.MeshStandardMaterial({color:p[1].convertSRGBToLinear(),metalness:hot||dark?.25:.85,roughness:hot?.38:dark?.5:.3,side:THREE.DoubleSide,clippingPlanes:[cutSolid]})));
    m.add(new THREE.LineSegments(new THREE.EdgesGeometry(p[0],28),new THREE.LineBasicMaterial({color:0x9fb3c8,transparent:true,opacity:.6,clippingPlanes:[cutLine]})));
  });
  m.children.forEach(function(x){x.position.copy(mid).negate()});m.scale.setScalar(k);
  var turn=new THREE.Group();turn.add(m);
  if(size.y>size.x&&size.y>=size.z)turn.rotation.z=-Math.PI/2;else if(size.z>size.x)turn.rotation.y=Math.PI/2;   /* long side along the screen */
  spin.add(turn);ready=true;
}
var W=0,H=0,px=1,cx=0,cy=0;
function size(){
  var a=host.getBoundingClientRect(),b=stage.getBoundingClientRect();W=a.width;H=a.height;
  R.setPixelRatio(Math.min(devicePixelRatio||1,1.75));R.setSize(W,H,false);C.aspect=W/H;C.updateProjectionMatrix();
  var tall=2*C.position.z*Math.tan(C.fov*Math.PI/360),u=tall/H;                       /* world units per pixel */
  cx=(b.left-a.left+b.width/2-W/2)*u;cy=-(b.top-a.top+b.height/2-H/2)*u;
  var wide=getComputedStyle(stage).position==="absolute";tilt=wide?POSE.wide:POSE.tilt;px=(wide&&POSE.tall?b.height*POSE.tall:Math.min(b.width*(wide&&POSE.wfit||POSE.fit),wide?1e9:b.height*1.95))*u;lean.position.set(cx,cy,0);lean.scale.setScalar(px);half=px*.62;
}
var ease=function(x){x=x<0?0:x>1?1:x;return x*x*(3-2*x)},t=0,last=0,mx=0,on=true;
function draw(){
  var c=t%19,f=still?1:c<1.2?0:c<5.2?ease((c-1.2)/4):c<14?1:1-ease((c-14)/3.4),x=cx-half+f*2*half;   /* drawing > solid > drawing */
  cutSolid.constant=x;cutLine.constant=-x;
  if(still||f>=1){cutLine.constant=-1e3}
  lean.rotation.set(POSE.pitch,0,-tilt);spin.rotation.y=POSE.yaw+Math.sin(t*Math.PI*2/19)*POSE.swing+mx*.15;
  R.render(S,C);
}
function loop(now){
  if(!on)return;requestAnimationFrame(loop);var dt=Math.min(.05,(now-last)/1000||0);last=now;t+=dt;draw();
}
function go(v){v=v&&!document.hidden;if(v===on&&last)return;on=v;if(on&&ready&&!still){last=performance.now();requestAnimationFrame(loop)}}
fetch("/scene/"+stage.dataset.model+".mesh").then(function(r){if(!r.ok)throw 0;return r.arrayBuffer()}).then(function(b){
  build(b);size();draw();cv.classList.add("in");
  new ResizeObserver(function(){size();draw()}).observe(host);
  if(still)return;
  addEventListener("pointermove",function(e){mx+=((e.clientX/innerWidth*2-1)-mx)*.08},{passive:true});
  var seen=true;new IntersectionObserver(function(e){seen=e[0].isIntersecting;go(seen)}).observe(host);
  document.addEventListener("visibilitychange",function(){go(seen)});
  last=performance.now();requestAnimationFrame(loop);
}).catch(function(){cv.remove();flat()});
window.__bg={at:function(x){on=false;t=x;draw();return cv}};
})();
