#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""The seasonal background of the two web pages (docs/snow-theme.md): writes the same
T3Season script block into Agent Studio and FamiGen Studio, with the switch's glyphs
from dev/icons/t3_glyphs.py. The date and the switch stay in lib/core/season.py.

    python dev/build_season_web.py          rewrite the block in both pages
    python dev/build_season_web.py --check  exit 1 when a page is out of date
"""
import io
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(HERE, 'icons'))
import t3_glyphs                        # noqa: E402

LIB = os.path.join(ROOT, 'lib')
PAGES = (os.path.join(LIB, 'core', 'agent_studio.html'),
         os.path.join(LIB, 'FamilyGen', 'studio', 'studio.js'))
BEGIN = '/* === T3 SEASON: written by dev/build_season_web.py, do not edit here === */'
END = '/* === END T3 SEASON === */'
# season -> (glyph, name, the switch's colour while on ('' = the page's ink),
# flakes on a 1440 x 900 page, kinds)
# kind = [colour, opacity, smallest radius, largest radius, shape]; colours = T3.Accent,
# T3.Plot.3, T3.Danger.Accent of T3Lab.Styles.xaml, as in GUI/Snow.SEASONS. An icon that is
# off lies under a grey slash (T3.TextDisabled).
LOOKS = (('snow', 'snow', 'Snow', '', 44, [['#0B9DB8', .4, 1, 2.6, 'dot']]),
         ('tet', 'lixi', 'Tet', '#D93A2B', 26, [['#B08F00', .38, 4, 5.5, 'petal'],
                                                 ['#D93A2B', .48, 9, 11, 'lixi']]))

SCRIPT = r'''var T3Season=(function(){
var LOOK=__LOOK__;
var now={season:'snow',on:false},btn=null,cv=null,ctx=null,parts=[],timer=0,
 still=!!(window.matchMedia&&matchMedia('(prefers-reduced-motion:reduce)').matches);
function icon(){if(!btn)return;var L=LOOK[now.season],t=L.name+(now.on?' on. Click to turn off':' off. Click to turn on');
 var NS=document.documentElement.namespaceURI.replace('1999/xhtml','2000/svg'),s=document.createElementNS(NS,'svg');
 function path(d,fill,rule){var p=document.createElementNS(NS,'path');p.setAttribute('d',d);p.setAttribute('style','stroke:none;fill:'+fill+';fill-rule:'+rule);s.appendChild(p)}
 s.setAttribute('viewBox','0 0 24 24');s.setAttribute('width','16');s.setAttribute('height','16');s.setAttribute('aria-hidden','true');
 path(L.glyph,now.on&&L.tint||'currentColor',L.rule);if(!now.on)path('__SLASH__','#A1A1AA','nonzero');
 while(btn.firstChild)btn.removeChild(btn.firstChild);btn.appendChild(s);
 btn.title=t;btn.setAttribute('aria-label',t)}
function seed(){var L=LOOK[now.season],n=Math.max(8,Math.round(L.n*innerWidth*innerHeight/1296000));parts=[];
 for(var i=0;i<n;i++){var k=L.kinds[i%L.kinds.length];parts.push({k:k,x:Math.random()*innerWidth,y:Math.random()*innerHeight,
  r:k[2]+Math.random()*(k[3]-k[2]),v:12+Math.random()*16,t:Math.random()*6.28,a:(Math.random()-.5)*.9})}}
function draw(){if(document.hidden||!cv)return;if(cv.width!==innerWidth||cv.height!==innerHeight){cv.width=innerWidth;cv.height=innerHeight}
 ctx.clearRect(0,0,cv.width,cv.height);
 for(var i=0;i<parts.length;i++){var p=parts[i],k=p.k,r=p.r;p.y+=p.v*.05;p.t+=.05;p.x+=Math.sin(p.t)*.3;
  if(p.y>cv.height+2*r){p.y=-2*r;p.x=Math.random()*cv.width}
  ctx.globalAlpha=k[1];ctx.fillStyle=k[0];ctx.beginPath();
  if(k[4]==='dot'){ctx.arc(p.x,p.y,r,0,6.2832);ctx.fill()}
  else if(k[4]==='petal'){ctx.ellipse(p.x,p.y,r*.6,r,p.a*3+p.t*.2,0,6.2832);ctx.fill()}
  else{ctx.save();ctx.translate(p.x,p.y);ctx.rotate(p.a+Math.sin(p.t)*.15);ctx.fillRect(-.55*r,-.8*r,1.1*r,1.6*r);
   ctx.fillStyle='#F4D58D';ctx.beginPath();ctx.arc(0,.1*r,.2*r,0,6.2832);ctx.fill();ctx.restore()}}
 ctx.globalAlpha=1}
function stop(){if(timer){clearInterval(timer);timer=0}if(cv){cv.parentNode&&cv.parentNode.removeChild(cv);cv=null}}
function run(){stop();if(!now.on||still)return;cv=document.createElement('canvas');cv.setAttribute('aria-hidden','true');
 cv.style.cssText='position:fixed;left:0;top:0;width:100%;height:100%;pointer-events:none;z-index:2147483000';
 document.body.appendChild(cv);ctx=cv.getContext('2d');seed();draw();timer=setInterval(draw,50)}
return{mount:function(el,toggle){btn=el;el.addEventListener('click',function(){toggle(!now.on)});icon()},
 set:function(v){if(!v||!LOOK[v.season]||(v.season===now.season&&!!v.on===now.on))return;now={season:v.season,on:!!v.on};icon();run()},
 now:function(){return now}}})();'''


def block():
    import json
    glyphs = t3_glyphs.all_glyphs()
    look = {}
    for season, on, name, tint, count, kinds in LOOKS:
        look[season] = {'name': name, 'tint': tint, 'n': count, 'kinds': kinds, 'glyph': glyphs[on],
                        'rule': 'nonzero' if on in t3_glyphs.NONZERO else 'evenodd'}
    data = json.dumps(look, sort_keys=True, separators=(',', ':'))
    return '\n'.join((BEGIN, SCRIPT.replace('__LOOK__', data).replace('__SLASH__', glyphs['slash']), END))


def updated(text):
    start, end = text.index(BEGIN), text.index(END) + len(END)
    return text[:start] + block() + text[end:]


def main(argv):
    stale = []
    for path in PAGES:
        with io.open(path, encoding='utf-8', newline='') as f:
            text = f.read()
        new = updated(text)
        if new != text:
            stale.append(os.path.relpath(path, ROOT))
            if '--check' not in argv:
                with io.open(path, 'w', encoding='utf-8', newline='') as f:
                    f.write(new)
    if stale:
        print('T3 SEASON: {} {}'.format('out of date in' if '--check' in argv else 'written to',
                                        ', '.join(stale)))
        return 1 if '--check' in argv else 0
    print('T3 SEASON: both pages up to date')
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
