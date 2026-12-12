#!/usr/bin/env python3
"""찬양 가사 자막 PPT 생성기.

사용법:
    python3 make_pptx.py song.json [--out 경로.pptx] [--template 틀.pptx] [--force]

song.json 형식:
    {"title": "곡 제목", "slides": [["첫째 줄", "둘째 줄"], ["...", "..."]]}

틀(template.pptx)의 1번 빈 슬라이드와 디자인은 그대로 두고,
2번부터 가사 슬라이드를 새로 채운다. 구역 이름과 오른쪽 위 제목도 곡 제목으로 바꾼다.
"""
import argparse
import json
import os
import re
import sys
import zipfile
from xml.dom import minidom
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
SLIDE_CT = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
SLIDE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
FONT = (
    '<a:latin typeface="나눔스퀘어_ac ExtraBold" panose="020B0600000101010101" pitchFamily="50" charset="-127"/>'
    '<a:ea typeface="나눔스퀘어_ac ExtraBold" panose="020B0600000101010101" pitchFamily="50" charset="-127"/>'
)


def para(text):
    return (
        f'<a:p><a:r><a:rPr lang="ko-KR" altLang="en-US" dirty="0">{FONT}</a:rPr>'
        f"<a:t>{escape(text)}</a:t></a:r></a:p>"
    )


def body(idx, shape_id, name, lines):
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="{name}"/>'
        f'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        f'<p:nvPr><p:ph type="body" sz="quarter" idx="{idx}"/></p:nvPr></p:nvSpPr><p:spPr/>'
        f'<p:txBody><a:bodyPr/><a:lstStyle/>{"".join(para(l) for l in lines)}</p:txBody></p:sp>'
    )


def build(template, out, title, slides):
    zin = zipfile.ZipFile(template)
    order = zin.namelist()
    files = {n: zin.read(n) for n in order}

    tmpl = files["ppt/slides/slide2.xml"].decode("utf8")
    slide_rels = files["ppt/slides/_rels/slide2.xml.rels"]
    head = tmpl[: tmpl.index("<p:sp>")]
    tail = tmpl[tmpl.rindex("</p:sp>") + 7 :]
    tail = re.sub(r"<p:extLst>.*?</p:extLst>", "", tail, count=1)

    rels = files["ppt/_rels/presentation.xml.rels"].decode("utf8")
    pres = files["ppt/presentation.xml"].decode("utf8")
    ct = files["[Content_Types].xml"].decode("utf8")

    # 1) 틀에 있던 가사 슬라이드(2번~)를 모두 뗀다.
    n = 2
    while f"ppt/slides/slide{n}.xml" in files:
        m = re.search(r'<Relationship [^>]*Target="slides/slide%d\.xml"[^>]*/>' % n, rels)
        rid = re.search(r'Id="([^"]+)"', m.group(0)).group(1)
        rels = rels.replace(m.group(0), "")
        sm = re.search(r'<p:sldId [^>]*r:id="%s"[^>]*/>' % rid, pres)
        sid = re.search(r' id="(\d+)"', sm.group(0)).group(1)
        pres = pres.replace(sm.group(0), "")
        pres = pres.replace('<p14:sldId id="%s"/>' % sid, "")
        ct = re.sub(r'<Override [^>]*PartName="/ppt/slides/slide%d\.xml"[^>]*/>' % n, "", ct)
        del files[f"ppt/slides/slide{n}.xml"]
        files.pop(f"ppt/slides/_rels/slide{n}.xml.rels", None)
        order = [x for x in order if x not in (f"ppt/slides/slide{n}.xml", f"ppt/slides/_rels/slide{n}.xml.rels")]
        n += 1

    # 2) 새 가사 슬라이드를 붙인다.
    used_rids = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels)]
    next_rid = max(used_rids) + 1
    used_sids = [int(x) for x in re.findall(r'<p:sldId [^>]*?id="(\d+)"', pres)]
    next_sid = max(used_sids + [2263]) + 1
    new_rel, new_sld, new_sec, new_ct = [], [], [], []
    for i, lines in enumerate(slides):
        n = i + 2
        name = f"ppt/slides/slide{n}.xml"
        files[name] = (
            head + body(10, 2, "텍스트 개체 틀 1", lines) + body(12, 3, "텍스트 개체 틀 2", [title]) + tail
        ).encode("utf8")
        files[f"ppt/slides/_rels/slide{n}.xml.rels"] = slide_rels
        order += [name, f"ppt/slides/_rels/slide{n}.xml.rels"]
        rid, sid = f"rId{next_rid + i}", next_sid + i
        new_rel.append(f'<Relationship Id="{rid}" Type="{SLIDE_REL}" Target="slides/slide{n}.xml"/>')
        new_sld.append(f'<p:sldId id="{sid}" r:id="{rid}"/>')
        new_sec.append(f'<p14:sldId id="{sid}"/>')
        new_ct.append(f'<Override PartName="/ppt/slides/slide{n}.xml" ContentType="{SLIDE_CT}"/>')

    rels = rels.replace("</Relationships>", "".join(new_rel) + "</Relationships>")
    pres = pres.replace("</p:sldIdLst>", "".join(new_sld) + "</p:sldIdLst>", 1)
    ct = ct.replace("</Types>", "".join(new_ct) + "</Types>")

    # 3) 둘째 구역(곡 구역)의 이름과 슬라이드 목록을 바꾼다.
    secs = list(re.finditer(r'<p14:section name="([^"]*)"[^>]*>.*?</p14:section>', pres, re.S))
    if len(secs) >= 2:
        old = secs[1].group(0)
        new = old.replace('name="%s"' % secs[1].group(1), 'name="%s"' % escape(title, {'"': "&quot;"}), 1)
        new = re.sub(r"<p14:sldIdLst\s*/>|<p14:sldIdLst>.*?</p14:sldIdLst>",
                     "<p14:sldIdLst>" + "".join(new_sec) + "</p14:sldIdLst>", new, count=1, flags=re.S)
        pres = pres.replace(old, new)

    files["ppt/_rels/presentation.xml.rels"] = rels.encode("utf8")
    files["ppt/presentation.xml"] = pres.encode("utf8")
    files["[Content_Types].xml"] = ct.encode("utf8")

    for name, data in files.items():
        if name.endswith((".xml", ".rels")):
            minidom.parseString(data)  # 깨진 XML이면 여기서 멈춘다

    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name in order:
            z.writestr(name, files[name])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("song", help="곡 정보 JSON 파일 ('-'이면 표준 입력)")
    ap.add_argument("--out", help="저장 경로 (기본: ~/Desktop/찬양/<제목>.pptx)")
    ap.add_argument("--template", default=os.path.join(HERE, "template.pptx"))
    ap.add_argument("--force", action="store_true", help="같은 이름의 파일이 있어도 덮어쓴다")
    a = ap.parse_args()

    song = json.load(sys.stdin if a.song == "-" else open(a.song, encoding="utf8"))
    title = song["title"].strip()
    slides = [[l.strip() for l in s if l.strip()] for s in song["slides"]]
    slides = [s for s in slides if s]
    if not title or not slides:
        sys.exit("제목과 가사 슬라이드가 필요합니다.")

    out = a.out or os.path.expanduser(f"~/Desktop/찬양/{title}.pptx")
    if os.path.exists(out) and not a.force:
        sys.exit(f"이미 있는 파일입니다 (덮어쓰려면 --force): {out}")

    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    build(a.template, out, title, slides)
    print(out)
    for i, s in enumerate(slides, start=2):
        print(f"{i}\t{' / '.join(s)}")


if __name__ == "__main__":
    main()
