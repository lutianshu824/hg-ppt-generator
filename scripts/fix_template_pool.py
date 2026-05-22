#!/usr/bin/env python3
"""
Step 1: Recolor suguang_cleaned.pptx → suguang_recolored.pptx
Step 2: Merge missing 曙光 slides into template-101.pptx
Step 3: Full recolor pass on the merged result
"""
import os, sys, glob, re, shutil, zipfile, tempfile, json

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATES = os.path.join(BASE, 'templates')
RECOLOR = os.path.join(BASE, 'scripts', 'recolor')

# Add recolor dir to path
sys.path.insert(0, RECOLOR)

MISSING_SLIDE_INDICES = [2, 3, 4, 5, 6, 17, 77, 78, 79, 80, 81, 82, 85, 86]

def run(cmd):
    print(f"  RUN: {cmd}")
    ret = os.system(cmd)
    if ret != 0:
        print(f"  ERROR (exit={ret})")
        return False
    return True

def step1_recolor_suguang():
    """Recolor suguang_cleaned.pptx using recolor_ppt.py."""
    print("\n=== Step 1: Recolor suguang_cleaned.pptx ===")
    src = os.path.join(TEMPLATES, 'suguang_cleaned.pptx')
    dst = os.path.join(TEMPLATES, 'suguang_recolored.pptx')
    script = os.path.join(RECOLOR, 'recolor_ppt.py')

    venv_python = os.path.expanduser('~/.claude/office-skills/venv/bin/python')
    return run(f'{venv_python} {script} {src} {dst}')


def step2_merge_slides():
    """Inject missing slides from suguang_recolored into standard-color."""
    print("\n=== Step 2: Merge missing slides ===")

    merged = os.path.join(TEMPLATES, 'template-101.pptx')
    source = os.path.join(TEMPLATES, 'suguang_recolored.pptx')
    output = os.path.join(TEMPLATES, 'standard-color-merged-full.pptx')

    # Unpack both
    tmp_merged = tempfile.mkdtemp(prefix='pptx_merged_')
    tmp_source = tempfile.mkdtemp(prefix='pptx_source_')

    with zipfile.ZipFile(merged, 'r') as z:
        z.extractall(tmp_merged)
    with zipfile.ZipFile(source, 'r') as z:
        z.extractall(tmp_source)

    # Count existing slides in merged
    merged_slides_dir = os.path.join(tmp_merged, 'ppt', 'slides')
    existing = sorted(glob.glob(os.path.join(merged_slides_dir, 'slide*.xml')))
    existing_nums = [int(re.search(r'slide(\d+)\.xml', f).group(1)) for f in existing]
    next_num = max(existing_nums) + 1

    source_slides_dir = os.path.join(tmp_source, 'ppt', 'slides')

    # Read presentation.xml to update slide count
    pres_xml_path = os.path.join(tmp_merged, 'ppt', 'presentation.xml')
    pres_xml = open(pres_xml_path).read()

    # Read [Content_Types].xml
    ct_xml_path = os.path.join(tmp_merged, '[Content_Types].xml')
    ct_xml = open(ct_xml_path).read()

    # Read ppt/_rels/presentation.xml.rels
    pres_rels_path = os.path.join(tmp_merged, 'ppt', '_rels', 'presentation.xml.rels')
    pres_rels = open(pres_rels_path).read()

    added = 0
    new_slide_entries = ''
    new_ct_entries = ''
    new_rel_entries = ''
    sld_id_max = 0

    # Find max sldId
    for m in re.finditer(r'<p:sldId id="(\d+)"', pres_xml):
        sld_id_max = max(sld_id_max, int(m.group(1)))

    rId_max = 0
    for m in re.finditer(r'Id="rId(\d+)"', pres_rels):
        rId_max = max(rId_max, int(m.group(1)))

    for slide_idx in MISSING_SLIDE_INDICES:
        src_slide = os.path.join(source_slides_dir, f'slide{slide_idx + 1}.xml')
        src_rels = os.path.join(source_slides_dir, '_rels', f'slide{slide_idx + 1}.xml.rels')

        if not os.path.exists(src_slide):
            print(f"  WARNING: slide{slide_idx + 1}.xml not found in source")
            continue

        target_num = next_num + added
        target_name = f'slide{target_num}'

        # Copy slide XML
        slide_content = open(src_slide).read()
        open(os.path.join(merged_slides_dir, f'{target_name}.xml'), 'w').write(slide_content)

        # Copy relationships if exist
        if os.path.exists(src_rels):
            rel_content = open(src_rels).read()
            open(os.path.join(merged_slides_dir, '_rels', f'{target_name}.xml.rels'), 'w').write(rel_content)

        # Copy media references if any
        src_media_dir = os.path.join(tmp_source, 'ppt', 'media')
        merged_media_dir = os.path.join(tmp_merged, 'ppt', 'media')
        os.makedirs(merged_media_dir, exist_ok=True)

        # Find images referenced by this slide's rels
        if os.path.exists(src_rels):
            for m in re.finditer(r'Target="(?:\.\./)?media/([^"]+)"', open(src_rels).read()):
                img = m.group(1)
                src_img = os.path.join(src_media_dir, img)
                if os.path.exists(src_img):
                    # Copy if not already present
                    dst_img = os.path.join(merged_media_dir, img)
                    if not os.path.exists(dst_img):
                        shutil.copy2(src_img, dst_img)

        sld_id_max += 1
        rId_max += 1
        new_slide_entries += f'<p:sldId id="{sld_id_max}" r:id="rId{rId_max}"/>\n'
        new_ct_entries += f'<Override PartName="/ppt/slides/{target_name}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>\n'
        new_rel_entries += f'<Relationship Id="rId{rId_max}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/{target_name}.xml"/>\n'

        added += 1
        print(f"  Added: slide{slide_idx + 1} → {target_name} (曙光 Slide {slide_idx + 1})")

    # Update presentation.xml — insert new sldId entries
    pres_xml = re.sub(r'(</p:sldIdLst>)', new_slide_entries + r'\1', pres_xml)
    open(pres_xml_path, 'w').write(pres_xml)

    # Update [Content_Types].xml
    ct_xml = re.sub(r'(</Types>)', new_ct_entries + r'\1', ct_xml)
    open(ct_xml_path, 'w').write(ct_xml)

    # Update presentation.xml.rels
    pres_rels = re.sub(r'(</Relationships>)', new_rel_entries + r'\1', pres_rels)
    open(pres_rels_path, 'w').write(pres_rels)

    # Repack
    if os.path.exists(output):
        os.remove(output)
    with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as zf:
        for root, _, files in os.walk(tmp_merged):
            for f in files:
                full = os.path.join(root, f)
                arc = os.path.relpath(full, tmp_merged)
                zf.write(full, arc)

    # Cleanup
    shutil.rmtree(tmp_merged)
    shutil.rmtree(tmp_source)

    print(f"\n  Merged: {added} slides added → {output}")

    # Verify
    from pptx import Presentation
    prs = Presentation(output)
    print(f"  Total slides: {len(prs.slides)}")
    return True


def step3_recolor_final():
    """Full recolor pass on the merged result."""
    print("\n=== Step 3: Full recolor ===")
    src = os.path.join(TEMPLATES, 'standard-color-merged-full.pptx')
    script = os.path.join(RECOLOR, 'recolor_ppt.py')

    if not os.path.exists(src):
        print("  ERROR: merged file not found")
        return False

    venv_python = os.path.expanduser('~/.claude/office-skills/venv/bin/python')
    # Backup current
    backup = os.path.join(TEMPLATES, 'standard-color-before-full-recolor.pptx')
    current = os.path.join(TEMPLATES, 'template-101.pptx')
    if os.path.exists(current):
        shutil.copy2(current, backup)
        print(f"  Backed up: {backup}")

    # Recolor merged → template-101.pptx
    return run(f'{venv_python} {script} {src} {current}')


def main():
    print("=== Template Pool Fix Pipeline ===")
    print(f"Missing slides to restore: {MISSING_SLIDE_INDICES}")
    print(f"  - Useful templates: slides 2,3,17")
    print(f"  - Closing pages: slides 4,5,6 (谢谢 variants)")
    print(f"  - Icon libraries: slides 77-86")
    print()

    if not step1_recolor_suguang():
        print("Step 1 failed")
        return 1

    if not step2_merge_slides():
        print("Step 2 failed")
        return 1

    if not step3_recolor_final():
        print("Step 3 failed")
        return 1

    print("\n=== DONE ===")
    print("Templates: template-101.pptx (now with all slides + recolor)")
    print("Backup: standard-color-before-full-recolor.pptx")
    return 0


if __name__ == '__main__':
    sys.exit(main())
