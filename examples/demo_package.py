"""Build a tiny synthetic OOXML fixture. Not a slideshow or a complete Office document."""
import argparse
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile
from xml.sax.saxutils import quoteattr

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
MORPH = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def rels(*relationships):
    xml = f'<Relationships xmlns="{REL}">'
    for rid, kind, target, mode in relationships:
        xml += (f'<Relationship Id={quoteattr(rid)} Type={quoteattr(R + "/" + kind)} '
                f'Target={quoteattr(target)} TargetMode={quoteattr(mode)}/>')
    return xml + "</Relationships>"


def shape(shape_id, name, *, picture=False, media=False):
    kind, nv = ("pic", "nvPicPr") if picture else ("sp", "nvSpPr")
    markup = '<a:videoFile r:link="rVid"/>' if media else ""
    return (f'<p:{kind}><p:{nv}><p:cNvPr id="{shape_id}" name={quoteattr(name)}/>'
            f'<p:nvPr>{markup}</p:nvPr></p:{nv}></p:{kind}>')


def slide(objects, suffix=""):
    prefix = f'<p:sld xmlns:p="{P}" xmlns:r="{R}" xmlns:p159="{MORPH}" xmlns:mc="{MC}" xmlns:a="{A}">'
    return prefix + f'<p:cSld><p:spTree>{objects}</p:spTree></p:cSld>{suffix}</p:sld>'


def make_demo(path, *, morph="byObject", duplicates=False, mismatch=False,
              media=None, timing=None, second_rel="slides/slide3.xml", invalid_xml=False):
    with ZipFile(path, "x", compression=ZIP_DEFLATED) as z:
        z.writestr("_rels/.rels", rels(("rDoc","officeDocument","ppt/presentation.xml","Internal")))
        z.writestr("ppt/presentation.xml", f'<p:presentation xmlns:p="{P}" xmlns:r="{R}">'
                   '<p:sldIdLst><p:sldId id="256" r:id="rFirst"/><p:sldId id="257" r:id="rSecond"/>'
                   '</p:sldIdLst></p:presentation>')
        z.writestr("ppt/_rels/presentation.xml.rels",
                   rels(("rFirst","slide","slides/slide9.xml","Internal"),
                        ("rSecond","slide",second_rel,"Internal")))
        z.writestr("ppt/slides/slide9.xml", slide(shape(2,"!!marker")))
        items = shape(2,"!!marker",picture=mismatch)
        if duplicates:
            items += shape(3,"!!marker")
        suffix = "" if morph is None else (
            '<mc:AlternateContent><mc:Choice Requires="p159"><p:transition>'
            f'<p159:morph option={quoteattr(morph)}/></p:transition></mc:Choice>'
            '<mc:Fallback><p:transition><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>')
        if timing is not None:
            suffix += f'<p:timing><p:tnLst><p:par><p:spTgt spid="{timing}"/></p:par></p:tnLst></p:timing>'
        if media:
            items += shape(4,"Test media",picture=True,media=True)
            external = media=="external"
            link = "https://example.invalid/clip.mp4" if external else "../media/demo.mp4"
            z.writestr("ppt/slides/_rels/slide3.xml.rels", rels(("rVid","video",link,"External" if external else "Internal")))
            if media=="present":
                z.writestr("ppt/media/demo.mp4", b"synthetic bytes, not a real clip")
        data = slide(items, suffix)
        if invalid_xml:
            data = '<!DOCTYPE slide [<!ENTITY marker "unsafe">]>' + data
        z.writestr("ppt/slides/slide3.xml", data)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("new_output", type=Path)
    args = parser.parse_args()
    if args.new_output.suffix.lower() != ".pptx":
        parser.error("specify a new .pptx file")
    make_demo(args.new_output)
