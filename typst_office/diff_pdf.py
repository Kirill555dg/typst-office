"""Visual PDF comparison, with a portable offline viewer. See DIFF.md."""

from __future__ import annotations

import hashlib
import json
from contextlib import closing
from dataclasses import dataclass
from difflib import SequenceMatcher
from itertools import zip_longest
from math import ceil, isfinite
from pathlib import Path
from tempfile import TemporaryDirectory

import pypdfium2 as pdfium
from PIL import Image, ImageChops, ImageOps
from pypdf import PdfReader


@dataclass(frozen=True)
class _Page:
    number: int
    pt: tuple[float, float]
    px: tuple[int, int]
    image: str
    body: bytes | None


def _check_size(w: int, h: int) -> None:
    if min(w, h) <= 0 or (Image.MAX_IMAGE_PIXELS and w * h > Image.MAX_IMAGE_PIXELS):
        raise ValueError(f"Недопустимый размер растра {w} × {h}. Проверьте PDF или уменьшите DPI.")


def _render(path: Path, folder: Path, assets: dict, dpi: int) -> list[_Page]:
    pages = []
    # PDFium 5 does not expose /UserUnit. Use pypdf for this multiplier only.
    with path.open("rb") as stream, pdfium.PdfDocument(path) as doc:
        doc.init_forms()
        reader = PdfReader(stream)
        if not len(doc):
            raise ValueError(f"Нет страниц в {path.name}.")
        for i in range(len(doc)):
            with closing(doc[i]) as page:
                unit = float(reader.pages[i].user_unit)
                pt = tuple(edge * unit for edge in page.get_size())
                if not all(isfinite(edge) and edge > 0 for edge in pt):
                    raise ValueError(f"Некорректный размер листа в {path.name}, с. {i+1}.")
                scale = dpi * unit / 72
                _check_size(*(ceil(edge * scale) for edge in page.get_size()))
                with closing(page.render(scale=scale, rev_byteorder=True, draw_annots=True)) as bitmap:
                    with bitmap.to_pil() as image:
                        key = (image.size, hashlib.sha256(image.tobytes()).digest())
                        if key not in assets:
                            name = f"images/p{len(assets)+1}.png"
                            image.save(folder / name, compress_level=3)
                            # Optional anchors for repeated headers and renumbered footers.
                            # Only used for pairing. Actual diff always uses the entire page.
                            margin = image.height // 10
                            with image.crop((0, margin, image.width, image.height - margin)) as mid:
                                body = None if mid.getextrema() == ((255, 255),) * 3 else (
                                    hashlib.sha256(mid.tobytes()).digest()
                                )
                            assets[key] = (name, body)
                        name, body = assets[key]
                        pages.append(_Page(i + 1, pt, image.size, name, body))
    return pages


def _pairs(old, new, *, by_body=False):
    """Match unchanged runs before pairing replacements by position."""
    if len(old) == len(new) or not old or not new:
        yield from zip_longest(old, new)
        return
    def anchor(p):
        return (p.body or p.image) if by_body else p.image
    matcher = SequenceMatcher(None, list(map(anchor, old)), list(map(anchor, new)), autojunk=False)
    for op, a, b, x, y in matcher.get_opcodes():
        if op == "replace" and not by_body:
            yield from _pairs(old[a:b], new[x:y], by_body=True)
        else:
            yield from zip_longest(old[a:b], new[x:y])


def _difference(root, left, right, threshold, item, seq):
    """Count changed pixels over the union of both sheets, anchored top left."""
    if not left or not right:
        page = left or right
        area = page.px[0] * page.px[1]
        return area, area, (0, 0, *page.px), page.image
    if left.image == right.image:
        return left.px[0] * left.px[1], 0, None, left.image

    w, h = item["canvas_px"]
    _check_size(w, h)
    with Image.open(root / left.image) as old, Image.open(root / right.image) as new:
        a, b = Image.new("RGB", (w, h), "white"), Image.new("RGB", (w, h), "white")
        a.paste(old)
        b.paste(new)
    r, g, blue = ImageChops.difference(a, b).split()
    mask = ImageChops.lighter(ImageChops.lighter(r, g), blue).point(
        [255 if n > threshold else 0 for n in range(256)]
    )
    del r, g, blue
    # Pixels outside one page are changes even when both colors would be white.
    if left.px != right.px:
        common = tuple(map(min, left.px, right.px))
        s1, s2 = Image.new("L", (w, h)), Image.new("L", (w, h))
        s1.paste(255, (0, 0, *left.px))
        s2.paste(255, (0, 0, *right.px))
        size_mask = ImageChops.difference(s1, s2)
        mask.paste(255, mask=size_mask)
        area = left.px[0] * left.px[1] + right.px[0] * right.px[1] - common[0] * common[1]
    else:
        area = w * h

    count = mask.histogram()[255]
    if not count:
        return area, 0, None, right.image
    old_gray, new_gray = a.convert("L"), b.convert("L")
    del a, b
    # Darker = added ink, lighter = removed ink. Equal luminance may hide a hue change.
    colors = Image.new("RGB", (w, h), "#7741bf")
    positive = [0] + [255] * 255
    colors.paste("#bd2854", mask=ImageChops.subtract(new_gray, old_gray).point(positive))
    colors.paste("#006aa9", mask=ImageChops.subtract(old_gray, new_gray).point(positive))
    if left.px != right.px:
        colors.paste("#f4acbf", mask=ImageChops.subtract(s1, s2))
        colors.paste("#8aceef", mask=ImageChops.subtract(s2, s1))
    output = ImageOps.colorize(new_gray, "#a2aab5", "white")
    output.paste(colors, mask=mask)
    name = f"images/d{seq}.png"
    output.save(root / name, compress_level=3)
    return area, count, mask.getbbox(), name


def _compare_pages(root, seq, old, new, threshold):
    resized = bool(old and new and old.pt != new.pt)
    canvas = tuple(map(max, old.px, new.px)) if old and new else (old or new).px
    item = {
        "index": seq,
        "before": old.number if old else None, "after": new.number if new else None,
        "before_size_pt": old.pt if old else None, "after_size_pt": new.pt if new else None,
        "before_px": old.px if old else None, "after_px": new.px if new else None,
        "canvas_px": canvas, "resized": resized,
    }
    area, count, bbox, diff = _difference(root, old, new, threshold, item, seq)
    status = ("added" if not old else "removed" if not new else
              "changed" if count or resized else "unchanged")
    item.update(status=status, compared_pixels=area, changed_pixels=count,
                changed_ratio=count/area, bbox=bbox,
                images={"before": old.image if old else None, "after": new.image if new else None,
                        "diff": diff})
    return item


def compare(before: Path, after: Path, output: Path, dpi: int = 144, threshold: int = 0) -> bool:
    """Write index.html, report.json and PNGs. Return True if any page differs."""
    if type(dpi) is not int or dpi < 1:
        raise ValueError("DPI должен быть положительным целым числом.")
    if type(threshold) is not int or not 0 <= threshold <= 255:
        raise ValueError("Порог должен быть целым числом от 0 до 255.")
    before, after, output = map(Path, (before, after, output))
    if output.exists() or output.is_symlink():
        raise FileExistsError(f"Выберите новый каталог для отчёта. {output} уже существует.")
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent, prefix=".diff-") as temp:
        root = Path(temp)
        (root / "images").mkdir()
        assets = {}
        old, new = [_render(p, root, assets, dpi) for p in (before, after)]
        pages = [_compare_pages(root, n, a, b, threshold)
                 for n, (a, b) in enumerate(_pairs(old, new), 1)]
        stats = {kind: sum(p["status"] == kind for p in pages)
                 for kind in ("added", "removed", "changed", "unchanged")}
        total = sum(p["compared_pixels"] for p in pages)
        changed = sum(p["changed_pixels"] for p in pages)
        changes = [p["index"] for p in pages if p["status"] != "unchanged"]
        stats.update(resized=sum(p["resized"] for p in pages), changed_pixels=changed,
                     compared_pixels=total, changed_ratio=changed/total, changes=changes)
        report = {"schema_version": 1, "changed": bool(changes), "dpi": dpi,
                  "threshold": threshold, "before": {"name": before.name, "pages": len(old)},
                  "after": {"name": after.name, "pages": len(new)}, "summary": stats, "pages": pages}
        (root / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n",
                                          encoding="utf-8")
        # No fetch() in file://. Escaping '<' also protects against </script> in a file name.
        data = json.dumps(report, ensure_ascii=True).replace("<", "\\u003c")
        (root / "index.html").write_text(_HTML.replace("__REPORT__", data), encoding="utf-8")
        if output.exists() or output.is_symlink():
            raise FileExistsError(output)
        root.rename(output)
    return bool(changes)


_HTML = r"""<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src 'self' file:; base-uri 'none'; form-action 'none'">
<title>Сравнение PDF</title>
<style>
*{box-sizing:border-box}
:root{color-scheme:light;--text:#17263d;--weak:#54657b;--stroke:#dde3ea;--accent:#1756af;
font:14px/1.45 system-ui,-apple-system,sans-serif;color:var(--text);font-variant-numeric:tabular-nums}
body{margin:0;height:100dvh;display:flex;flex-direction:column;background:#fff}
button,a,input{font:inherit}button{background:white;border:1px solid var(--stroke);border-radius:7px;
padding:7px 12px;color:inherit;cursor:pointer}
button:hover:not(:disabled),button[aria-pressed=true]{color:var(--accent);background:#e8f1ff}
button:disabled{opacity:.42;cursor:auto}button:focus-visible,a:focus-visible,input:focus-visible{outline:2px solid #117ade;outline-offset:2px}
a{color:var(--accent);text-decoration:none}a:hover{text-decoration:underline}
h1,h2,p{margin:0}h1{font-size:20px;letter-spacing:-.4px}h2{font-size:16px}
header,.row,.toolbar,.foot,.group{display:flex;align-items:center;gap:12px}
header,.toolbar,.foot{justify-content:space-between}
header{padding:16px 24px;border-bottom:1px solid var(--stroke)}
.logo{width:37px;height:40px;flex-shrink:0}
small,.small{font-size:12px;color:var(--weak)}
#files{max-width:60vw;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--weak)}
.layout{display:grid;grid-template-columns:274px minmax(0,1fr);flex:1;min-height:0}
aside{border-right:1px solid var(--stroke);display:flex;flex-direction:column;min-height:0}
.summary{padding:20px 18px 14px}
#counts{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin:12px 0 16px}
#counts strong{display:block;font-size:23px;font-weight:600;line-height:1.3}
#counts span{font-size:11.5px}
.list{overflow:auto;padding:0 10px 12px;flex:1}
.list button{display:grid;align-items:center;width:100%;margin-bottom:3px;grid-template-columns:9px 1fr auto;gap:11px;
text-align:left;padding:11px 10px;border-color:transparent}
.list button[aria-current=true]{background:#e9f2ff;color:#113e79;border-color:#accbf2}
.list small{display:block;font-size:11.5px;margin-top:3px}
.dot{width:8px;height:8px;background:#a5b0bf;border-radius:50%}
.changed{color:#95510b}.added{color:#006aa9}.removed{color:#bd2854}
.dot.changed{background:#d47d1e}.dot.removed{background:#bd2854}.dot.added{background:#006aa9}
.percentage{font-size:12px}
.sidefoot{padding:14px 18px;border-top:1px solid var(--stroke);font-size:12px;color:var(--weak)}
.check{display:flex;align-items:center;gap:6px;cursor:pointer;font-size:13px}
input[type=checkbox]{accent-color:var(--accent);width:15px;height:15px;margin:0}
main{min-height:0;display:flex;flex-direction:column}
.toolbar{padding:11px 18px;border-bottom:1px solid var(--stroke);flex-wrap:wrap}
.group{gap:4px}
.modes{padding:3px;border-radius:9px;background:#eef2f6}
.modes button{border:0;background:transparent;font-size:13px;padding:6px 11px;color:#425066}
.modes button[aria-pressed=true]{background:white;color:var(--accent);box-shadow:0 1px 3px #00102b24}
.icon{padding:4px 11px;font-size:17px}
#zoom{min-width:76px;font-size:13px;padding:7px}
#position{min-width:50px;text-align:center;font-size:13px}
.inspector{display:flex;justify-content:space-between;align-items:center;gap:10px;padding:11px 18px;flex-wrap:wrap}
#detail{font-size:12px;color:var(--weak);margin-top:3px}
#key{display:flex;gap:10px;flex-wrap:wrap;font-size:12px}
#key i{display:inline-block;width:10px;height:10px;margin-right:5px;border-radius:2px}
#viewer{min-height:0;flex:1;overflow:auto;display:flex;align-items:flex-start;padding:20px;
background-color:#e8edf3;box-shadow:inset 0 1px 0 #dce3eb}
#paper{position:relative;flex:none;margin:auto;box-shadow:0 2px 6px #21324d25,0 12px 25px #21324d10;
background:repeating-linear-gradient(45deg,#d9e1eb,#d9e1eb 4px,#f2f4f8 4px,#f2f4f8 8px)}
#paper img{position:absolute;top:0;left:0;display:block;user-select:none;pointer-events:none}
#layer{position:absolute;inset:0;clip-path:inset(0 calc(100% - var(--split)) 0 0);background:inherit}
#strip{position:absolute;height:100%;width:2px;background:#1756af;top:0;left:var(--split);pointer-events:none}
#strip:after{content:"↔";position:absolute;top:50%;left:50%;transform:translate(-50%,-50%);background:var(--accent);
width:33px;line-height:33px;border-radius:50%;text-align:center;color:#fff;box-shadow:0 2px 5px #14254250;font-weight:bold}
#slider{position:absolute;inset:0;margin:0;width:100%;height:100%;opacity:0;cursor:ew-resize}
#slider:focus-visible + #strip:after{outline:3px solid #82c2ff}
.foot{padding:12px 18px;border-top:1px solid var(--stroke);gap:6px;font-size:12px;color:var(--weak);flex-wrap:wrap}
[hidden]{display:none!important}
@media(max-width:900px){.layout{grid-template-columns:220px minmax(0,1fr)}.summary{padding:14px 10px}
#counts{gap:5px}.list{padding:0 5px}.list button{gap:6px;padding:8px}.toolbar{gap:8px;padding:10px}.modes{order:-1}}
@media(max-width:700px){header{padding:10px 14px}.logo{display:none}header h1{font-size:17px}
#files{font-size:11px}.layout{display:flex;flex-direction:column}.summary{display:flex;align-items:center;justify-content:space-between;gap:3px}
#counts,.sidefoot,.foot small{display:none}.summary h2{font-size:13px}.list{display:flex;gap:4px;padding:0 6px 4px;flex:none}
.list button{flex:none;width:auto}.list small,.percentage{display:none}aside{border-bottom:1px solid var(--stroke);min-height:auto}
main{flex:1}.modes{width:100%;justify-content:center}.modes button{flex:1;padding:5px 2px;font-size:12px}
.inspector{padding:7px 10px;gap:4px}#key{font-size:11px}#viewer{padding:12px}.foot{padding:8px 12px}
#detail{font-size:11px}#pageTitle{font-size:14px}.toolbar{padding:7px 10px}.layout aside{max-height:102px}}
</style>
</head>
<body>
<header>
<div class="row">
<svg class="logo" viewBox="0 0 40 42" aria-hidden="true">
<rect x="3" y="2" width="25" height="31" rx="4" fill="none" stroke="#bd2854" stroke-width="2.5"/>
<rect x="13" y="10" width="25" height="31" rx="4" fill="white" stroke="#006aa9" stroke-width="2.5"/>
<path d="M18 19h15M18 25h11M18 31h13" stroke="#006aa9" stroke-width="2.5"/>
</svg>
<div><h1>Сравнение PDF</h1><p id="files"></p></div></div>
<a href="report.json" download>Скачать JSON</a>
</header>
<div class="layout">
<aside>
<div class="summary">
<h2 id="overview"></h2>
<div id="counts"></div>
<label class="check"><input id="filter" type="checkbox">Только отличия</label>
</div>
<nav id="list" class="list" aria-label="Страницы документа"></nav>
<div class="sidefoot"><span id="settings"></span><br>← → Листы &nbsp; · &nbsp; 1–4 Режимы</div>
</aside>
<main>
<div class="toolbar">
<div class="group">
<button class="icon" id="prev" title="Предыдущий лист" aria-label="Предыдущий лист">‹</button>
<span id="position"></span>
<button class="icon" id="next" title="Следующий лист" aria-label="Следующий лист">›</button>
</div>
<div class="group modes" role="group" aria-label="Режим просмотра">
<button data-mode="before">Было</button><button data-mode="after">Стало</button>
<button data-mode="split">Шторка</button><button data-mode="diff">Различия</button>
</div>
<div class="group">
<button id="minus" class="icon" aria-label="Уменьшить">−</button>
<button id="zoom" title="Вписать страницу в окно">Вписать</button>
<button id="plus" class="icon" aria-label="Увеличить">+</button>
</div>
</div>
<div class="inspector">
<div aria-live="polite"><h2 id="pageTitle"></h2><p id="detail"></p></div>
<div id="key"></div>
</div>
<div id="viewer">
<div id="paper" style="--split:50%">
<img id="base" alt="Страница">
<div id="layer" hidden><img id="old" alt="Исходная страница"></div>
<input type="range" min="0" max="100" value="50" id="slider" aria-label="Граница сравнения" hidden>
<span id="strip" hidden></span>
</div>
</div>
<div class="foot"><span id="pixels"></span><small id="footnote"></small></div>
</main>
</div>
<script id="data" type="application/json">__REPORT__</script>
<script>
'use strict';
const $=id=>document.getElementById(id);
const report=JSON.parse($('data').textContent), stats=report.summary, pages=report.pages;
const names={unchanged:'Без изменений',added:'Добавлена',removed:'Удалена',changed:'Изменена'};
const modes=[...document.querySelectorAll('[data-mode]')];
const count=n=>n.toLocaleString('ru-RU');
const percent=r=>r>0&&r<0.0001?'< 0,01 %':(r*100).toLocaleString('ru-RU',{maximumFractionDigits:2})+' %';
const mm=pt=>pt.map(n=>Number((n*25.4/72).toFixed(2)).toLocaleString('ru-RU')).join(' × ')+' мм';
const nums=p=>(p.before??'—')+' → '+(p.after??'—');
const text=(tag,v,cls='')=>{const e=document.createElement(tag);e.className=cls;e.textContent=v;return e};
const label=p=>p.resized?'Изменён размер':names[p.status];
let selected=pages.find(p=>p.status!=='unchanged')||pages[0],items,mode=report.changed?'diff':'after',zoom=1;
$('files').textContent=report.before.name+' ('+report.before.pages+') → '+report.after.name+' ('+report.after.pages+')';
$('files').title=$('files').textContent;
$('overview').textContent=report.changed?'Отличия на листах: '+stats.changes.length:'Страницы совпадают';
for (const [k,v] of [['changed','Изменено'],['added','Добавлено'],['removed','Удалено']]) {
  const box=text('span',v);box.prepend(text('strong',stats[k],k));$('counts').append(box)
}
$('settings').textContent=report.dpi+' DPI · Порог '+report.threshold+' из 255';
$('filter').checked=report.changed;
$('filter').disabled=!report.changed;
function list(){
  items=pages.filter(p=>!$('filter').checked||p.status!=='unchanged');
  if(!items.includes(selected)) selected=items[0];
  $('list').replaceChildren();
  for(const p of items){
    const b=document.createElement('button'), title=text('span',nums(p));
    b.id='p'+p.index;title.append(text('small',label(p)));
    b.append(text('span','','dot '+p.status),title,text('span',percent(p.changed_ratio),'percentage'));
    b.onclick=()=>choose(p);$('list').append(b)
  }
  choose(selected)
}
function choose(p){
  if(!p) return;
  selected=p;
  const i=items.indexOf(p);
  $('list').querySelector('[aria-current]')?.removeAttribute('aria-current');
  const current=$('p'+p.index);
  current.setAttribute('aria-current','true');
  current.scrollIntoView({block:'nearest',inline:'nearest'});
  $('position').textContent=(i+1)+' / '+items.length;
  $('prev').disabled=i===0;$('next').disabled=i===items.length-1;
  $('pageTitle').textContent='Страница '+nums(p)+' · '+label(p);
  $('detail').textContent=p.resized ? mm(p.before_size_pt)+' → '+mm(p.after_size_pt) : mm(p.after_size_pt||p.before_size_pt);
  $('pixels').textContent=count(p.changed_pixels)+' из '+count(p.compared_pixels)+' пикселей · '+percent(p.changed_ratio);
  $('footnote').textContent='Во всём документе · '+percent(stats.changed_ratio);
  for(const b of modes){
    const key=b.dataset.mode;
    b.disabled=key==='split'?(!p.before||!p.after):!p.images[key]
  }
  $('viewer').scrollTo(0,0);
  display()
}
function place(id,file,px){
  const img=$(id),[w,h]=selected.canvas_px;
  img.style.width=(100*px[0]/w)+'%';img.style.height=(100*px[1]/h)+'%';
  img.src=file
}
function display(){
  const p=selected;
  const active=modes.find(b=>b.dataset.mode===mode).disabled?'diff':mode;
  for(const b of modes) b.setAttribute('aria-pressed',String(b.dataset.mode===active));
  const split=active==='split';
  for(const id of ['layer','slider','strip']) $(id).hidden=!split;
  $('key').replaceChildren();
  if(split){
    place('old',p.images.before,p.before_px);
    $('key').textContent='Слева было · Справа стало'
  }else if(active==='diff'){
    if(!p.before||!p.after) $('key').textContent=!p.before?'Новый лист целиком':'Удалённый лист целиком';
    else if(p.changed_pixels){
      for(const [color,title] of [['#bd2854','Светлее'],['#006aa9','Темнее'],['#7741bf','Смена цвета']]){
        const token=text('span',title), dot=document.createElement('i');dot.style.background=color;
        token.prepend(dot);$('key').append(token)
      }
    }
  }
  const key=split?'after':active;
  place('base',p.images[key],p[key+'_px']||p.canvas_px);
  resize()
}
function resize(){
  const [w,h]=selected.canvas_px,v=$('viewer'),pad=parseFloat(getComputedStyle(v).padding)*2;
  const factor=Math.max(0.01,Math.min((v.clientWidth-pad)/w,(v.clientHeight-pad)/h))*zoom;
  $('paper').style.width=Math.round(w*factor)+'px';$('paper').style.height=Math.round(h*factor)+'px';
  $('zoom').textContent=Math.round(100*zoom)+' %';
  $('minus').disabled=zoom<=1;$('plus').disabled=zoom>=8
}
$('slider').oninput=e=>$('paper').style.setProperty('--split',e.target.value+'%');
$('filter').onchange=list;
for(const b of modes) b.onclick=()=>{mode=b.dataset.mode;display()};
$('prev').onclick=()=>choose(items[items.indexOf(selected)-1]);
$('next').onclick=()=>choose(items[items.indexOf(selected)+1]);
$('minus').onclick=()=>{zoom=Math.max(1,zoom/1.35);resize()};
$('plus').onclick=()=>{zoom=Math.min(8,zoom*1.35);resize()};
$('zoom').onclick=()=>{zoom=1;resize()};
window.addEventListener('keydown',e=>{
  if(e.ctrlKey||e.altKey||e.metaKey||e.target===$('slider'))return;
  if(e.key==='ArrowRight')$('next').click();
  if(e.key==='ArrowLeft')$('prev').click();
  if(['1','2','3','4'].includes(e.key))modes[Number(e.key)-1].click()
});
new ResizeObserver(resize).observe($('viewer'));
list();
</script>
</body>
</html>
"""
