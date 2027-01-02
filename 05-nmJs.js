
(function(){
  var dongTatCa=function(){document.querySelectorAll('.nm-panel').forEach(function(p){p.classList.add('hidden');});
    document.querySelectorAll('.nm-gb').forEach(function(b){b.setAttribute('aria-expanded','false');});};
  window.nmMo=function(k,e){
    if(e){e.stopPropagation();}
    var g=document.querySelector('.nm-g[data-nm="'+k+'"]'); if(!g) return;
    var p=g.querySelector('.nm-panel'), b=g.querySelector('.nm-gb'), mo=!p.classList.contains('hidden');
    dongTatCa(); if(mo) return;
    p.classList.remove('hidden'); b.setAttribute('aria-expanded','true'); p.classList.remove('nm-right');
    var r=p.getBoundingClientRect(); if(r.right>window.innerWidth-8) p.classList.add('nm-right');
  };
  document.addEventListener('click',function(e){
    var it=e.target.closest&&e.target.closest('.nm-panel .nm-item');
    if(it){ if(it.tagName==='BUTTON') setTimeout(dongTatCa,0); return; }   // nhãn nhập file: đóng khi chọn xong (sự kiện change)
    if(!(e.target.closest&&e.target.closest('.nm-panel'))) dongTatCa();
  });
  document.addEventListener('change',function(e){ if(e.target.closest&&e.target.closest('.nm-panel')) dongTatCa(); });
  document.addEventListener('keydown',function(e){ if(e.key==='Escape') dongTatCa(); });
  function hien(el){ return !el.classList.contains('hidden') && el.offsetParent!==null || (el.closest('.nm-panel')&&!el.classList.contains('hidden')); }
  window.nmCapNhat=function(){
    document.querySelectorAll('.nm-g').forEach(function(g){
      var its=g.querySelectorAll('.nm-panel > .nm-item'), co=0, dem=0;
      its.forEach(function(it){ if(!it.classList.contains('hidden')){ co++;
        it.querySelectorAll('span[id^="badge"]').forEach(function(bd){ if(!bd.classList.contains('hidden')){ var n=parseInt((bd.innerText||'').replace(/[^0-9]/g,''),10); dem+= isNaN(n)?1:n; } }); } });
      g.style.display = co? '' : 'none';
      var d=g.querySelector('.nm-dot'); if(dem>0){ d.textContent= dem>99?'99+':String(dem); d.classList.remove('hidden'); } else d.classList.add('hidden');
    });
  };
  setInterval(window.nmCapNhat,1500); document.addEventListener('DOMContentLoaded',function(){ setTimeout(window.nmCapNhat,300); });
})();
