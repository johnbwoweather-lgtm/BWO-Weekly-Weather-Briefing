"""Turn a loop's frames into an MP4 and a one-slide PowerPoint with a Start / Stop button.

In PowerPoint the loop starts by itself and repeats. The button, or a click on the picture, stops and restarts it;
PowerPoint also shows its own play bar when the mouse is over the loop."""
import os, subprocess, tempfile

P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'


def make_mp4(frames, out, step=.75, last=1.5, size="1920:1080"):
    """frames: image files in order. Returns the length in milliseconds."""
    with tempfile.NamedTemporaryFile("w", suffix=".txt", delete=False) as f:
        for i, x in enumerate(frames):
            f.write(f"file '{os.path.abspath(x)}'\nduration {last if i == len(frames) - 1 else step}\n")
        f.write(f"file '{os.path.abspath(frames[-1])}'\n")
    total = step * (len(frames) - 1) + last
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", f.name, "-vf", f"scale={size}:flags=lanczos,fps=20,tpad=stop_mode=clone:stop_duration=3,format=yuv420p", "-r", "20", "-t", str(total),
                    "-c:v", "libx264", "-preset", "slow", "-tune", "stillimage", "-crf", "25", "-g", "15", "-movflags", "+faststart", out], check=True)
    os.unlink(f.name)
    return int(total * 1000)


def timing(video, button, ms):
    """Slide animation: play on arrival, repeat, and pause or resume from the button or the picture. ids are shape ids."""
    tgt = lambda s: f'<p:tgtEl><p:spTgt spid="{s}"/></p:tgtEl>'
    now = '<p:stCondLst><p:cond delay="0"/></p:stCondLst>'

    def click(shape, i):
        return (f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="{i}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0">{tgt(shape)}</p:cond></p:stCondLst>'
                f'<p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst><p:par><p:cTn id="{i + 1}" fill="hold">{now}<p:childTnLst><p:par><p:cTn id="{i + 2}" fill="hold">{now}<p:childTnLst><p:par>'
                f'<p:cTn id="{i + 3}" presetID="2" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect">{now}<p:childTnLst><p:cmd type="call" cmd="togglePause"><p:cBhvr><p:cTn id="{i + 4}" dur="1" fill="hold"/>{tgt(video)}</p:cBhvr></p:cmd>'
                f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0">{tgt(shape)}</p:cond></p:nextCondLst></p:seq>')
    return ('<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>'
            f'<p:childTnLst><p:par><p:cTn id="4" fill="hold">{now}<p:childTnLst><p:par><p:cTn id="5" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="afterEffect">{now}'
            f'<p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="6" dur="{ms}" fill="hold"/>{tgt(video)}</p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
            '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
            f'<p:video><p:cMediaNode vol="80000"><p:cTn id="7" repeatCount="indefinite" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn>{tgt(video)}</p:cMediaNode></p:video>'
            + click(video, 8) + click(button, 13) + '</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>')


def button_xml(i, x, y, w, h):
    """Rounded navy Start / Stop button; position and size in EMU."""
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="Start Stop button" descr="Starts and stops the loop"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
            '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 22000"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="0D4280"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>'
            '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1400" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
            '<a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:rPr><a:t>Start / Stop</a:t></a:r></a:p></p:txBody></p:sp>')


def make_pptx(mp4, poster, title, ms, out):
    from pptx import Presentation
    from pptx.util import Inches
    from lxml import etree
    from PIL import Image
    import io
    pic = io.BytesIO(); Image.open(poster).convert("RGB").resize((1600, 900), Image.LANCZOS).save(pic, "PNG"); pic.seek(0)
    prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); h = Inches(6.8); w = int(h * 16 / 9); x = (prs.slide_width - w) // 2
    v = s.shapes.add_movie(mp4, x, Inches(.08), w, h, poster_frame_image=pic, mime_type="video/mp4"); v.name = title
    b = v.shape_id + 1; bw, bh = Inches(1.9), Inches(.42)
    s.shapes._spTree.append(etree.fromstring(f'<r {P}>{button_xml(b, (prs.slide_width - bw) // 2, Inches(6.99), bw, bh)}</r>')[0])
    for t in s._element.findall("{http://schemas.openxmlformats.org/presentationml/2006/main}timing"): s._element.remove(t)
    s._element.append(etree.fromstring(f'<r {P}>{timing(v.shape_id, b, ms)}</r>')[0])
    prs.core_properties.title = title; prs.core_properties.author = "Blue Water Outlook"; prs.save(out)
