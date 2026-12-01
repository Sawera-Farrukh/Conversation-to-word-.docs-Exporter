import argparse
import copy
import io
import json
import os
import queue
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import threading
import zipfile
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse

from docx import Document
from lxml import etree
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

PROVIDERS = {
    "claude.ai": "Claude",
    "chatgpt.com": "ChatGPT",
    "openai.com": "ChatGPT",
    "doubao.com": "Doubao",
    "deepseek.com": "DeepSeek",
    "kimi.com": "Kimi",
    "moonshot.cn": "Kimi",
    "gemini.google.com": "Gemini",
    "g.co": "Gemini",
    "perplexity.ai": "Perplexity",
    "qianwen.com": "Qwen",
    "tongyi.aliyun.com": "Qwen",
    "yuanbao.tencent.com": "Yuanbao",
    "grok.com": "Grok",
    "poe.com": "Poe",
    "copilot.microsoft.com": "Copilot",
}


def provider_name(url: str) -> str:
    host = urlparse(url).netloc.lower()
    for key, name in PROVIDERS.items():
        if key in host:
            return name
    return "AI"


# ==========================================================================
# 1. EXTRACTION
# ==========================================================================

USER_WORDS = {"user", "human", "question", "prompt", "me", "you", "send", "self", "customer"}
BOT_WORDS = {"assistant", "bot", "ai", "model", "answer", "claude", "gpt", "chatgpt", "receive", "response"}
ROLE_KEYS = ("role", "sender", "author", "author_role", "message_type", "from", "speaker")
TEXT_KEYS = ("content", "text", "message", "answer", "body", "markdown", "value")


def norm_role(v):
    if isinstance(v, dict):
        v = v.get("role")
    if isinstance(v, str):
        s = v.lower().strip()
        if s in USER_WORDS:
            return "user"
        if s in BOT_WORDS:
            return "assistant"
    return None


def text_of(v, depth=0) -> str:
    """Pull readable text out of strings / nested JSON / content blocks."""
    if depth > 5 or v is None:
        return ""
    if isinstance(v, str):
        s = v.strip()
        if s[:1] in "{[" and len(s) > 1:
            try:
                inner = text_of(json.loads(s), depth + 1)
                if inner:
                    return inner
            except Exception:
                pass
        return s
    if isinstance(v, list):
        return "\n\n".join(t for t in (text_of(x, depth + 1) for x in v) if t)
    if isinstance(v, dict):
        if v.get("type") in ("image", "image_url", "file", "tool_use", "tool_result"):
            return ""
        for k in ("text", "content", "parts", "markdown"):
            if k in v:
                t = text_of(v[k], depth + 1)
                if t:
                    return t
    return ""


def as_message(d):
    """If dict d looks like one chat message, return {"role","text"}; else None."""
    if not isinstance(d, dict):
        return None
    if not any(k in d for k in ROLE_KEYS) and isinstance(d.get("message"), dict):
        d = d["message"]  
    role = next((r for r in (norm_role(d.get(k)) for k in ROLE_KEYS if k in d) if r), None)
    if not role:
        return None
    for k in TEXT_KEYS:
        if k in d:
            t = text_of(d[k])
            if t:
                return {"role": role, "text": t}
    return None


def find_messages(obj):
    """Walk any JSON and return the best list of chat messages found inside."""
    best = []

    def score(msgs):
        roles = {m["role"] for m in msgs}
        return (len(roles) == 2, len(msgs))

    def walk(node, depth=0):
        nonlocal best
        if depth > 14:
            return
        children = None
        if isinstance(node, list):
            children = node
        elif isinstance(node, dict):
            children = list(node.values())
        if children is None:
            return
        if len(children) >= 2 and all(isinstance(c, dict) for c in children):
            msgs = [m for m in (as_message(c) for c in children) if m]
            if len(msgs) >= 2 and score(msgs) > score(best):
                best = msgs
        for c in children:
            walk(c, depth + 1)

    walk(obj)
    return dedupe(best) if best and len({m["role"] for m in best}) == 2 else []


def dedupe(msgs):
    out = []
    for m in msgs:
        if not out or out[-1] != m:
            out.append(m)
    return out


def parse_claude_snapshot(data: dict):
    msgs = []
    for m in data.get("chat_messages", []):
        role = "user" if m.get("sender") == "human" else "assistant"
        parts = [b.get("text", "") for b in (m.get("content") or []) if b.get("type") == "text"]
        text = "\n\n".join(p for p in parts if p).strip() or (m.get("text") or "").strip()
        if text:
            msgs.append({"role": role, "text": text})
    return msgs


def json_blobs_from_html(html: str):
    """JSON embedded in <script> tags (e.g. window._ROUTER_DATA = {...})."""
    out, dec = [], json.JSONDecoder()
    for m in re.finditer(r"<script[^>]*>(.*?)</script>", html, re.S):
        body = m.group(1).strip()
        if len(body) < 50:
            continue
        for ch in "{[":
            start = body.find(ch)
            if 0 <= start < 200:
                try:
                    obj, _ = dec.raw_decode(body[start:])
                    out.append(obj)
                    break
                except Exception:
                    pass
    return out


TOMD_JS = r"""
const MATH_CLS=/katex|mathjax|math[-_](inline|block|display)/i;
const TEX_ATTRS=['data-custom-copy-text','data-tex','data-latex','data-math','data-formula','data-source','data-original','data-code','aria-label','alt','title'];
const DELIM_ATTRS=['data-custom-copy-text','data-tex','data-latex','data-math'];
const DELIM_START=/^\s*(\\\[|\\\(|\$)/;
function looksTex(s){return s.length<3000&&/\\[a-zA-Z]+|[\^_{}]/.test(s);}
function stripDelims(s){
  s=s.trim();let m;
  if((m=s.match(/^\\\[([\s\S]*)\\\]$/))) return {t:m[1].trim(),d:true,delim:true};
  if((m=s.match(/^\$\$([\s\S]*)\$\$$/))) return {t:m[1].trim(),d:true,delim:true};
  if((m=s.match(/^\\\(([\s\S]*)\\\)$/))) return {t:m[1].trim(),d:false,delim:true};
  if((m=s.match(/^\$([\s\S]*)\$$/))) return {t:m[1].trim(),d:false,delim:true};
  return {t:s,d:null,delim:false};
}
function isMath(node){
  const cl=typeof node.className==='string'?node.className:'';
  if(MATH_CLS.test(cl)) return true;
  if(node.tagName.toLowerCase()==='mjx-container') return true;
  for(const k of DELIM_ATTRS){const v=node.getAttribute(k);if(v&&DELIM_START.test(v)) return true;}
  return false;
}
function findTex(el){
  const a=el.querySelector('annotation[encoding="application/x-tex"]');
  if(a) return {t:a.textContent.trim(),d:null};
  const cands=[el].concat(Array.from(el.querySelectorAll(DELIM_ATTRS.map(k=>'['+k+']').join(','))).slice(0,2));
  for(const c of cands) for(const k of TEX_ATTRS){
    const v=c.getAttribute(k); if(!v) continue;
    const r=stripDelims(v); if(r.delim||looksTex(r.t)) return r;
  }
  return null;
}
function mathMd(node){
  const r=findTex(node), cl=typeof node.className==='string'?node.className:'';
  const disp=(r&&r.d!==null&&r.d!==undefined)?r.d
    :(/katex-display|math[-_](block|display)/i.test(cl)||!!node.querySelector('.katex-display')||getComputedStyle(node).display==='block');
  if(r&&r.t){
    const t=disp?r.t:r.t.replace(/\s*\n\s*/g,' ');
    return disp?'\n\n$$'+t+'$$\n\n':'$'+t+'$';
  }
  // No TeX source anywhere in the page: tag the element so Python can screenshot it
  const tgt=node.querySelector('.katex')||node.querySelector('mjx-math')||node;  // tight box, not the full-width row
  let id=tgt.getAttribute('data-c2d-eq');
  if(!id){window.__c2dEq=(window.__c2dEq||0)+1;id=String(window.__c2dEq);tgt.setAttribute('data-c2d-eq',id);}
  return disp?'\n\n@@EQIMG'+id+'@@\n\n':'@@EQIMG'+id+'@@';
}
function cell(n){return toMd(n,0).replace(/\s*\n\s*/g,' ').trim();}
function toMd(node, depth){
  if(node.nodeType===3) return node.textContent.replace(/\s+/g,' ');
  if(node.nodeType!==1) return '';
  const tag=node.tagName.toLowerCase();
  if(['script','style','button','svg','noscript','textarea','input'].includes(tag)) return '';
  const cl=node.classList;
  if(isMath(node)) return mathMd(node);
  if(tag==='pre'){const c=node.querySelector('code')||node;return '\n\n```\n'+c.innerText.replace(/\n+$/,'')+'\n```\n\n';}
  if(tag==='table'){
    const rows=Array.from(node.querySelectorAll('tr')).map(tr=>Array.from(tr.children).map(cell));
    if(!rows.length) return '';
    const w=Math.max(...rows.map(r=>r.length));
    const line=r=>'| '+Array.from({length:w},(_,i)=>r[i]||'').join(' | ')+' |';
    return '\n\n'+line(rows[0])+'\n|'+' --- |'.repeat(w)+'\n'+rows.slice(1).map(line).join('\n')+'\n\n';
  }
  if(tag==='ul'||tag==='ol'){
    let n=0,out='\n';
    for(const li of node.children){
      if(li.tagName.toLowerCase()!=='li') continue;
      n++;
      const body=Array.from(li.childNodes).map(c=>toMd(c,depth+1)).join('').replace(/\n{2,}/g,'\n').trim();
      out+='  '.repeat(depth)+(tag==='ol'?n+'. ':'- ')+body+'\n';
    }
    return out+'\n';
  }
  const inner=Array.from(node.childNodes).map(c=>toMd(c,depth)).join('');
  if(/^h[1-6]$/.test(tag)) return '\n\n'+'#'.repeat(+tag[1])+' '+inner.trim()+'\n\n';
  if(tag==='p') return '\n\n'+inner.trim()+'\n\n';
  if(tag==='br') return '\n';
  if(tag==='hr') return '\n\n---\n\n';
  if(tag==='strong'||tag==='b'){const t=inner.trim();return t?'**'+t+'**':'';}
  if(tag==='em'||tag==='i'){const t=inner.trim();return t?'*'+t+'*':'';}
  if(tag==='code') return '`'+inner+'`';
  if(tag==='blockquote') return '\n\n'+inner.trim().split('\n').map(l=>'> '+l).join('\n')+'\n\n';
  const d=getComputedStyle(node).display;
  if(['block','flex','grid','list-item','table'].includes(d)) return '\n'+inner+'\n';
  return inner;
}
const clean=s=>s.replace(/[ \t]+\n/g,'\n').replace(/\n{3,}/g,'\n\n').trim();
"""

DOM_JS = "() => {" + TOMD_JS + r"""
  const rules = [
    ['[data-message-author-role]', el => el.getAttribute('data-message-author-role')],
    ['[data-testid="send_message"]', () => 'user'],
    ['[data-testid="receive_message"]', () => 'assistant'],
    ['[data-testid="user-message"]', () => 'user'],
    ['.font-claude-response', () => 'assistant'],
  ];
  let items = [];
  for (const [sel, f] of rules)
    for (const el of document.querySelectorAll(sel)) items.push({el, role: f(el)});
  items = items.filter(a => !items.some(b => b !== a && b.el.contains(a.el)));
  items.sort((a, b) => (a.el.compareDocumentPosition(b.el) & 4) ? -1 : 1);
  return items.map(i => ({role: i.role, text: clean(toMd(i.el, 0))}))
              .filter(m => m.text && (m.role === 'user' || m.role === 'assistant'));
}"""

BODY_JS = "() => {" + TOMD_JS + " return clean(toMd(document.body, 0)); }"


EQ_SCALE = 3  # screenshot sharpness for formulas that have no LaTeX source in the page
EQ_TOKEN = re.compile(r"@@EQIMG(\d+)@@")


def grab_equation_images(page, dom_msgs, body_text, log=print):
    """Some sites ship rendered formulas with NO LaTeX source. For those, the page extractor leaves a
    token (@@EQIMG12@@); here we screenshot each formula so it can be placed in Word as a picture."""
    ids = set(EQ_TOKEN.findall(body_text or ""))
    for m in dom_msgs:
        ids.update(EQ_TOKEN.findall(m["text"]))
    display_ids = set()
    for t in [body_text or ""] + [m["text"] for m in dom_msgs]:
        display_ids.update(re.findall(r"(?m)^@@EQIMG(\d+)@@$", t))
    imgs = {}
    if not ids:
        return imgs
    log(f"Capturing {len(ids)} formula image(s)...")
    # hide floating buttons / sticky bars so they can never cover a formula
    page.evaluate("""() => { for (const el of document.querySelectorAll('body *')) {
        const p = getComputedStyle(el).position;
        if ((p === 'fixed' || p === 'sticky') && !el.querySelector('[data-c2d-eq]')) el.style.visibility = 'hidden'; } }""")
    box_js = """([n, padB]) => {
        const el = document.querySelector('[data-c2d-eq="' + n + '"]');
        if (!el) return null;
        el.scrollIntoView({block: 'center', inline: 'nearest'});
        const parts = el.querySelectorAll('.base, mjx-math');          // real content, not the full-width row
        let L = 1e9, T = 1e9, R = -1e9, B = -1e9;
        for (const p of (parts.length ? parts : [el])) {
            const r = p.getBoundingClientRect();
            if (!r.width || !r.height) continue;
            L = Math.min(L, r.left); T = Math.min(T, r.top); R = Math.max(R, r.right); B = Math.max(B, r.bottom);
        }
        if (R < L) return null;
        const padT = 2;                                                  // padB: display formulas need room for sub/superscripts
        const y0 = Math.max(0, T - padT), y1 = Math.min(window.innerHeight, B + padB);
        return {x: Math.max(0, L - 2), y: y0, width: R - L + 4, height: y1 - y0};
    }"""
    for n in sorted(ids, key=int):
        try:
            box = page.evaluate(box_js, [n, 7 if n in display_ids else 2])
            if not box:
                continue
            page.wait_for_timeout(30)
            png = page.screenshot(type="png", omit_background=True, clip=box)
            w, h = struct.unpack(">II", png[16:24])
            imgs[n] = (png, w / EQ_SCALE, h / EQ_SCALE)  # size in CSS pixels
        except Exception:
            pass
    return imgs


def launch_browser(p, headless):
    for kw in ({}, {"channel": "msedge"}, {"channel": "chrome"}):
        try:
            return p.chromium.launch(headless=headless, **kw)
        except Exception:
            continue
    raise RuntimeError("No browser found. Run once:  playwright install chromium")


def fetch_conversation(url: str, show_browser=False, method="auto", log=print) -> dict:
    try:
        from playwright.sync_api import TimeoutError as PWTimeout
        from playwright.sync_api import sync_playwright
    except ImportError:
        raise RuntimeError("Playwright is missing. Run:  pip install playwright  then  playwright install chromium")

    captured = []
    with sync_playwright() as p:
        log("Starting browser...")
        browser = launch_browser(p, headless=not show_browser)
        page = browser.new_page(user_agent=USER_AGENT, viewport={"width": 1280, "height": 900},
                                device_scale_factor=EQ_SCALE)

        def on_response(resp):
            try:
                if "json" in (resp.headers.get("content-type") or "") and resp.status == 200:
                    captured.append((resp.url, resp.json()))
            except Exception:
                pass

        page.on("response", on_response)
        log("Opening the link...")
        try:
            page.goto(url, wait_until="networkidle", timeout=60_000)
        except PWTimeout:
            log("Page is slow to settle, continuing anyway...")
        page.wait_for_timeout(2000)

        log("Scrolling to load the full conversation...")
        page.mouse.move(640, 450)
        for _ in range(8):
            page.mouse.wheel(0, 5000)
            page.wait_for_timeout(400)

        title = (page.title() or "Conversation").strip()
        html = page.content()
        dom_msgs = page.evaluate(DOM_JS)
        body_text = page.evaluate(BODY_JS).strip()
        eq_images = grab_equation_images(page, dom_msgs, body_text, log)
        browser.close()

    messages, used = [], ""

    if method in ("auto", "json"):
        for u, data in captured:  # Claude's own snapshot endpoint
            if "chat_snapshots" in u and isinstance(data, dict):
                messages = parse_claude_snapshot(data)
                title = data.get("snapshot_name") or title
                used = "Claude snapshot data"
                break
        if not messages:
            for source, blobs in (("network data", [d for _, d in captured]),
                                  ("embedded page data", json_blobs_from_html(html))):
                for blob in blobs:
                    found = find_messages(blob)
                    if len(found) > len(messages):
                        messages, used = found, source
                if messages:
                    break

    if (method == "dom") or (method == "auto" and not messages):
        if dom_msgs:
            messages, used = dedupe(dom_msgs), "page layout"

    if method == "text" or not messages:
        if body_text:
            messages = [{"role": "assistant", "text": body_text}]
            used = "plain page text (could not separate speakers)"

    if not messages:
        raise RuntimeError("Nothing could be extracted. The link may be private or expired.")

    log(f"Extracted {len(messages)} message(s) from {used}.")
    return {"title": title, "source": url, "provider": provider_name(url), "messages": messages,
            "eq_images": eq_images}


def load_from_json(path: str) -> dict:
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    if "chat_messages" in data:
        return {"title": data.get("snapshot_name", "Conversation"), "source": path,
                "provider": "Claude", "messages": parse_claude_snapshot(data)}
    return {"title": data.get("title", "Conversation"), "source": path,
            "provider": data.get("provider", "AI"), "messages": data["messages"]}


# ==========================================================================
# 2. WORD DOCUMENT
# ==========================================================================

BODY_FONT, EAST_FONT, CODE_FONT = "Calibri", "Microsoft YaHei", "Consolas"
USER_COLOR, BOT_COLOR = RGBColor(0x1F, 0x4E, 0x79), RGBColor(0xB5, 0x4A, 0x1E)


def set_style_font(style, latin, east):
    style.font.name = latin
    rf = style.element.get_or_add_rPr().get_or_add_rFonts()
    rf.set(qn("w:eastAsia"), east)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]


PPR_AFTER_SHD = ("w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct",
                 "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd",
                 "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents",
                 "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
                 "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr",
                 "w:sectPr", "w:pPrChange")


def shade(paragraph, fill="F2F2F2"):
    shd = OxmlElement("w:shd")
    for k, v in (("val", "clear"), ("color", "auto"), ("fill", fill)):
        shd.set(qn(f"w:{k}"), v)
    paragraph._p.get_or_add_pPr().insert_element_before(shd, *PPR_AFTER_SHD)


def border_below(paragraph):
    borders, bottom = OxmlElement("w:pBdr"), OxmlElement("w:bottom")
    for k, v in (("val", "single"), ("sz", "4"), ("space", "1"), ("color", "BFBFBF")):
        bottom.set(qn(f"w:{k}"), v)
    borders.append(bottom)
    paragraph._p.get_or_add_pPr().insert_element_before(borders, "w:shd", *PPR_AFTER_SHD)


def code_run(run, size):
    run.font.name = CODE_FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), EAST_FONT)
    run.font.size = Pt(size)



W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MATH_RE = r"\$\$[^$]+?\$\$|(?<![\\$])\$(?=\S)[^$\n]+?(?<=\S)\$(?!\d)"
OMML_CACHE = {}
EQ_IMAGES = {}                 
DISPLAY_MATH_ALIGN = "left"    
_PANDOC = {"exe": None, "checked": False, "warned": False}


def find_pandoc():
    if not _PANDOC["checked"]:
        _PANDOC["checked"] = True
        _PANDOC["exe"] = shutil.which("pandoc")
        if not _PANDOC["exe"]:
            try:
                import pypandoc
                _PANDOC["exe"] = pypandoc.get_pandoc_path()
            except Exception:
                pass
    return _PANDOC["exe"]


def normalize_math(text: str) -> str:
    """Turn \\[ ... \\] and \\( ... \\) into $$ ... $$ and $ ... $."""
    text = re.sub(r"\\\[(.+?)\\\]", lambda m: "\n$$" + m.group(1).strip() + "$$\n", text, flags=re.S)
    return re.sub(r"\\\((.+?)\\\)", lambda m: "$" + m.group(1).strip() + "$", text, flags=re.S)


def _tidy_tex(t: str) -> str:
    return re.sub(r"\n\s*\n", "\n", t.strip())


def _pandoc_omml(items):
    """items: [(tex, display)] -> list of OMML elements (or None), one pandoc call."""
    exe = find_pandoc()
    if not exe or not items:
        return [None] * len(items)
    md = "\n\n".join(("$$" + t + "$$") if d else ("$" + t + "$") for t, d in items)
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "m.docx")
        try:
            r = subprocess.run([exe, "-f", "markdown+tex_math_dollars", "-t", "docx", "-o", out],
                               input=md.encode("utf-8"), capture_output=True, timeout=120)
            if r.returncode != 0:
                return [None] * len(items)
            with zipfile.ZipFile(out) as z:
                root = etree.fromstring(z.read("word/document.xml"))
        except Exception:
            return [None] * len(items)
    paras = root.findall(f".//{{{W_NS}}}body/{{{W_NS}}}p")
    if len(paras) != len(items):
        return None  
    res = []
    for p, (_, display) in zip(paras, items):
        el = p.find(f"{{{M_NS}}}oMathPara") if display else None
        if el is None:
            el = p.find(f".//{{{M_NS}}}oMath")
        el = fix_omml_order(el)
        if el is not None and display and etree.QName(el).localname == "oMathPara":
            pr = el.find(f"{{{M_NS}}}oMathParaPr")      
            if pr is None:
                pr = etree.Element(f"{{{M_NS}}}oMathParaPr")
                el.insert(0, pr)
            jc = pr.find(f"{{{M_NS}}}jc")
            if jc is None:
                jc = etree.SubElement(pr, f"{{{M_NS}}}jc")
            jc.set(f"{{{M_NS}}}val", DISPLAY_MATH_ALIGN)
        res.append(el)
    return res


OMML_ORDER = {
    "rPr": ["lit", "nor", "scr", "sty", "brk", "aln"],
    "dPr": ["begChr", "sepChr", "endChr", "grow", "shp", "ctrlPr"],
}


def fix_omml_order(el):
    if el is None:
        return el
    for tag, order in OMML_ORDER.items():
        for node in el.iter(f"{{{M_NS}}}{tag}"):
            kids = list(node)
            rank = lambda k: order.index(etree.QName(k).localname) if etree.QName(k).localname in order else 99
            for k in kids:
                node.remove(k)
            for k in sorted(kids, key=rank):
                node.append(k)
    return el


def prepare_equations(messages, log=print):
    """Convert every equation in the conversation up-front (fast: one pandoc call)."""
    found = []
    for m in messages:
        t = re.sub(r"```.*?```", "", normalize_math(m["text"]), flags=re.S)
        for d in re.findall(r"\$\$(.+?)\$\$", t, flags=re.S):
            found.append((_tidy_tex(d), True))
        t = re.sub(r"\$\$.+?\$\$", "", t, flags=re.S)
        for d in re.findall(MATH_RE, t):
            found.append((_tidy_tex(d.strip("$")), False))
    items = [k for k in dict.fromkeys(found) if k not in OMML_CACHE and k[0]]
    if not items:
        return
    if not find_pandoc():
        log("Note: pandoc not found, equations will appear as plain LaTeX. "
            "Fix: pip install pypandoc_binary")
        return
    log(f"Converting {len(items)} equation(s) to Word equations...")
    res = _pandoc_omml(items)
    if res is None:  
        res = [(_pandoc_omml([it]) or [None])[0] for it in items]
    for it, el in zip(items, res):
        OMML_CACHE[it] = el


def get_omml(tex, display):
    key = (_tidy_tex(tex), display)
    if key not in OMML_CACHE:
        res = _pandoc_omml([key])
        OMML_CACHE[key] = res[0] if res else None
    return OMML_CACHE[key]


def add_math(paragraph, tex, display=False):
    el = get_omml(tex, display)
    if el is not None:
        paragraph._p.append(copy.deepcopy(el))
    else:  
        r = paragraph.add_run(tex)
        r.italic = True
        r.font.name = "Cambria Math"


def add_eq_image(paragraph, eq_id, display=False):
    img = EQ_IMAGES.get(eq_id)
    if not img:
        paragraph.add_run("[formula]").italic = True
        return
    png, w, h = img
    k = 0.92   
    paragraph.add_run().add_picture(io.BytesIO(png), width=min(Inches(6.3), Inches(w / 96 * k)))


def add_display_math(doc, tex):
    p = doc.add_paragraph()
    p.alignment = (WD_ALIGN_PARAGRAPH.CENTER if DISPLAY_MATH_ALIGN == "center"
                   else WD_ALIGN_PARAGRAPH.LEFT)
    add_math(p, tex, display=True)


INLINE_RE = re.compile(r"(" + MATH_RE + r"|@@EQIMG\d+@@|\*\*.+?\*\*|`[^`]+`|\*[^*\s][^*]*?\*)")


def add_inline(paragraph, text, bold=False, italic=False):
    for tok in INLINE_RE.split(text):
        if not tok:
            continue
        if EQ_TOKEN.fullmatch(tok):
            add_eq_image(paragraph, EQ_TOKEN.fullmatch(tok).group(1))
        elif tok.startswith("$") and tok.endswith("$") and len(tok) > 2 and re.fullmatch(MATH_RE, tok):
            add_math(paragraph, tok.strip("$").strip(), display=False)
        elif tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            add_inline(paragraph, tok[2:-2], bold=True, italic=italic)
        elif tok.startswith("`") and tok.endswith("`") and len(tok) > 2:
            code_run(paragraph.add_run(tok[1:-1]), 10)
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            add_inline(paragraph, tok[1:-1], bold=bold, italic=True)
        else:
            r = paragraph.add_run(tok)
            r.bold, r.italic = bold or None, italic or None


def add_table(doc, rows):
    rows = [r for r in rows if not re.fullmatch(r"\s*\|?[\s:\-|]+\|?\s*", r)]
    cells = [[c.strip() for c in r.strip().strip("|").split("|")] for r in rows]
    if not cells:
        return
    n = max(len(r) for r in cells)
    table = doc.add_table(rows=len(cells), cols=n)
    table.style = "Table Grid"
    for i, row in enumerate(cells):
        for j in range(n):
            para = table.cell(i, j).paragraphs[0]
            add_inline(para, row[j] if j < len(row) else "")
            if i == 0:
                for run in para.runs:
                    run.bold = True
    doc.add_paragraph()


def add_markdown(doc, text):
    lines, i, in_code = normalize_math(text.replace("\r\n", "\n")).split("\n"), 0, False
    while i < len(lines):
        line, s = lines[i], lines[i].strip()
        if s.startswith("```"):
            in_code = not in_code
            i += 1
            continue
        if in_code:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.left_indent = Inches(0.2)
            code_run(p.add_run(line or " "), 9.5)
            shade(p)
            i += 1
            continue
        if EQ_TOKEN.fullmatch(s):
            p = doc.add_paragraph()
            p.alignment = (WD_ALIGN_PARAGRAPH.CENTER if DISPLAY_MATH_ALIGN == "center"
                           else WD_ALIGN_PARAGRAPH.LEFT)
            add_eq_image(p, EQ_TOKEN.fullmatch(s).group(1), display=True)
            i += 1
            continue
        if s.startswith("$$"):
            buf = s
            while buf.count("$$") < 2 and i + 1 < len(lines):
                i += 1
                buf += "\n" + lines[i]
            m = re.fullmatch(r"\$\$(.+?)\$\$", buf.strip(), re.S)
            if m:
                add_display_math(doc, m.group(1).strip())
                i += 1
                continue
            add_inline(doc.add_paragraph(), buf.replace("\n", " "))
            i += 1
            continue
        if s.startswith("|"):
            block = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                block.append(lines[i])
                i += 1
            add_table(doc, block)
            continue
        if not s or re.fullmatch(r"[-*_]{3,}", s):
            i += 1
            continue
        m = re.match(r"^(#{1,6})\s+(.*)", s)
        if m:
            add_inline(doc.add_heading(level=min(len(m.group(1)) + 2, 5)), m.group(2))
        elif (m := re.match(r"^(\s*)[-*+•]\s+(.*)", line)):
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.left_indent = Inches(0.25 + 0.25 * (len(m.group(1)) // 2))
            add_inline(p, m.group(2))
        elif (m := re.match(r"^(\s*)(\d+)[.)、]\s*(.*)", line)):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.5)
            p.paragraph_format.first_line_indent = Inches(-0.25)
            p.add_run(f"{m.group(2)}.  ")
            add_inline(p, m.group(3))
        elif s.startswith(">"):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.3)
            add_inline(p, s.lstrip("> ").strip())
            for r in p.runs:
                r.italic = True
        else:
            add_inline(doc.add_paragraph(), s)
        i += 1


def build_document(conv: dict, out_path: str):
    EQ_IMAGES.clear()
    EQ_IMAGES.update(conv.get("eq_images") or {})
    prepare_equations(conv["messages"])
    doc = Document()
    z = doc.settings.element.find(qn("w:zoom"))
    if z is not None and z.get(qn("w:percent")) is None:
        z.set(qn("w:percent"), "100")
    sec = doc.sections[0]
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Inches(1)

    for name in ("Normal", "Title", "Heading 1", "Heading 2", "Heading 3", "Heading 4", "Heading 5",
                 "List Bullet"):
        set_style_font(doc.styles[name], BODY_FONT, EAST_FONT)
    doc.styles["Normal"].font.size = Pt(11)
    doc.styles["Normal"].paragraph_format.space_after = Pt(6)

    t = doc.add_heading(conv["title"], level=0)
    t.alignment = WD_ALIGN_PARAGRAPH.LEFT
    meta = doc.add_paragraph()
    r = meta.add_run(f"Source: {conv['source']}\nExported: {datetime.now():%d %B %Y, %H:%M}")
    r.font.size, r.font.color.rgb = Pt(9), RGBColor(0x80, 0x80, 0x80)

    bot = conv.get("provider") or "AI"
    for msg in conv["messages"]:
        is_user = msg["role"] == "user"
        label = doc.add_paragraph()
        label.paragraph_format.space_before = Pt(14)
        label.paragraph_format.space_after = Pt(4)
        label.paragraph_format.keep_with_next = True
        run = label.add_run("You" if is_user else bot)
        run.bold, run.font.size = True, Pt(12)
        run.font.color.rgb = USER_COLOR if is_user else BOT_COLOR
        border_below(label)
        add_markdown(doc, msg["text"])

    doc.save(out_path)


# ==========================================================================
# 3. SHARED "RUN" 
# ==========================================================================


def safe_filename(name: str) -> str:
    name = re.sub(r"[^\w\s-]", "", name).strip()
    return re.sub(r"\s+", "_", name)[:60] or "conversation"


def unique_path(path: Path) -> Path:
    n, p = 1, path
    while p.exists():
        p = path.with_name(f"{path.stem}_{n}{path.suffix}")
        n += 1
    return p


def export(url, out_path=None, out_dir=None, show_browser=False, method="auto", log=print) -> Path:
    conv = fetch_conversation(url, show_browser, method, log)
    if out_path:
        path = Path(out_path)
    else:
        path = unique_path(Path(out_dir or ".") / f"{safe_filename(conv['title'])}.docx")
    log("Creating Word document...")
    build_document(conv, str(path))
    log(f"Done! Saved to: {path}")
    return path


def default_dir() -> Path:
    desk = Path.home() / "Desktop"
    return desk if desk.exists() else Path.home()


def open_file(path):
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.run(["open", path])
    else:
        subprocess.run(["xdg-open", path])


def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Chat to Word Exporter")
    root.geometry("680x470")
    root.minsize(560, 420)

    url_var = tk.StringVar()
    dir_var = tk.StringVar(value=str(default_dir()))
    show_var = tk.BooleanVar(value=False)
    q, result = queue.Queue(), {"path": None}

    frm = ttk.Frame(root, padding=14)
    frm.pack(fill="both", expand=True)
    frm.columnconfigure(0, weight=1)

    ttk.Label(frm, text="1. Paste the conversation link here:", font=("Segoe UI", 10, "bold")).grid(
        row=0, column=0, columnspan=2, sticky="w")
    url_entry = ttk.Entry(frm, textvariable=url_var, font=("Segoe UI", 10))
    url_entry.grid(row=1, column=0, sticky="ew", pady=(4, 12), ipady=3)
    url_entry.focus()

    def paste():
        try:
            url_var.set(root.clipboard_get().strip())
        except tk.TclError:
            pass

    ttk.Button(frm, text="Paste", command=paste).grid(row=1, column=1, padx=(6, 0), pady=(4, 12))

    ttk.Label(frm, text="2. Save the Word file in this folder:", font=("Segoe UI", 10, "bold")).grid(
        row=2, column=0, columnspan=2, sticky="w")
    ttk.Entry(frm, textvariable=dir_var).grid(row=3, column=0, sticky="ew", pady=(4, 8), ipady=3)

    def browse():
        d = filedialog.askdirectory(initialdir=dir_var.get())
        if d:
            dir_var.set(d)

    ttk.Button(frm, text="Browse...", command=browse).grid(row=3, column=1, padx=(6, 0), pady=(4, 8))
    ttk.Checkbutton(frm, text="Show the browser window (try this if extraction fails)",
                    variable=show_var).grid(row=4, column=0, columnspan=2, sticky="w", pady=(0, 10))

    go_btn = ttk.Button(frm, text="3. Export to Word")
    go_btn.grid(row=5, column=0, sticky="w", ipadx=10, ipady=4)
    open_btn = ttk.Button(frm, text="Open file", state="disabled",
                          command=lambda: result["path"] and open_file(str(result["path"])))
    open_btn.grid(row=5, column=1, padx=(6, 0))

    log_box = tk.Text(frm, height=10, state="disabled", wrap="word", font=("Consolas", 9))
    log_box.grid(row=6, column=0, columnspan=2, sticky="nsew", pady=(12, 0))
    frm.rowconfigure(6, weight=1)

    def log(msg):
        q.put(("log", msg))

    def poll():
        try:
            while True:
                kind, val = q.get_nowait()
                if kind == "log":
                    log_box.config(state="normal")
                    log_box.insert("end", val + "\n")
                    log_box.see("end")
                    log_box.config(state="disabled")
                elif kind == "done":
                    go_btn.config(state="normal")
                    result["path"] = val
                    open_btn.config(state="normal")
                elif kind == "error":
                    go_btn.config(state="normal")
                    messagebox.showerror("Export failed", val)
        except queue.Empty:
            pass
        root.after(120, poll)

    def start():
        url = url_var.get().strip()
        if not re.match(r"^https?://", url):
            messagebox.showwarning("Link needed", "Please paste a full link starting with http:// or https://")
            return
        go_btn.config(state="disabled")
        open_btn.config(state="disabled")
        log_box.config(state="normal")
        log_box.delete("1.0", "end")
        log_box.config(state="disabled")

        def work():
            try:
                path = export(url, out_dir=dir_var.get(), show_browser=show_var.get(), log=log)
                q.put(("done", path))
            except Exception as e:
                log(f"ERROR: {e}")
                q.put(("error", str(e)))

        threading.Thread(target=work, daemon=True).start()

    go_btn.config(command=start)
    root.bind("<Return>", lambda e: start())
    poll()
    root.mainloop()


def main():
    ap = argparse.ArgumentParser(description="Export a conversation link to a Word file.")
    ap.add_argument("url", nargs="?", help="Conversation link (omit to open the window)")
    ap.add_argument("-o", "--output", help="Output .docx path")
    ap.add_argument("--method", choices=["auto", "json", "dom", "text"], default="auto",
                    help="Extraction method (default: auto)")
    ap.add_argument("--show-browser", action="store_true", help="Show the browser while extracting")
    ap.add_argument("--from-json", help="Build from a local JSON file instead of a link")
    args = ap.parse_args()

    if not args.url and not args.from_json:
        return run_gui()

    if args.from_json:
        conv = load_from_json(args.from_json)
        out = args.output or f"{safe_filename(conv['title'])}.docx"
        build_document(conv, out)
        print(f"Saved to {out}")
    else:
        try:
            export(args.url, out_path=args.output, show_browser=args.show_browser, method=args.method)
        except Exception as e:
            sys.exit(f"Error: {e}")


if __name__ == "__main__":
    main()