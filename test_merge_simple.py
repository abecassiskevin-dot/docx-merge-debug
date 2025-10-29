#!/usr/bin/env python3
"""
Test script to reproduce Skills Matrix alignment issue with docxcompose

Usage:
    python3 test_merge_simple.py cover.docx skills_matrix.docx output.docx

Problem:
    After merging, page 2 (Skills Matrix) has a vertical gap at the top
    instead of starting flush with the top of the page.
"""

import sys
from docx import Document
from docx.shared import Pt
from docx.enum.section import WD_SECTION
from docxcompose.composer import Composer


def clean_empty_paragraphs(doc):
    """Remove empty paragraphs at the beginning of the document"""
    body = doc.element.body
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

    elements_to_remove = []

    print("\n=== Analyzing document structure ===")
    for i, elem in enumerate(body):
        tag = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag

        if tag == 'p':
            # Check if paragraph is empty
            text_elems = elem.findall('.//w:t', ns)
            text_content = ''.join([t.text for t in text_elems if t.text])

            if not text_content.strip():
                print(f"Element {i+1}: Empty paragraph - WILL REMOVE")
                elements_to_remove.append(elem)
            else:
                print(f"Element {i+1}: Paragraph with text - STOP")
                break
        elif tag == 'tbl':
            print(f"Element {i+1}: Table - STOP")
            break
        else:
            print(f"Element {i+1}: {tag}")

    # Remove empty paragraphs
    for elem in elements_to_remove:
        body.remove(elem)

    print(f"\n✓ Removed {len(elements_to_remove)} empty paragraphs")

    # Show what's left at the beginning
    print("\n=== Structure after cleaning ===")
    for i, elem in enumerate(list(body)[:5]):
        tag = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
        print(f"Element {i+1}: {tag}")


def reset_first_paragraph_spacing(doc):
    """Reset spacing of first paragraph to 0"""
    if doc.paragraphs:
        first_para = doc.paragraphs[0]
        first_para.paragraph_format.space_before = Pt(0)
        first_para.paragraph_format.space_after = Pt(0)
        print("\n✓ Reset first paragraph spacing to 0")


def copy_margins(target_doc, source_doc):
    """Copy margins from source to target document"""
    source_section = source_doc.sections[0]

    for section in target_doc.sections:
        section.top_margin = source_section.top_margin
        section.bottom_margin = source_section.bottom_margin
        section.left_margin = source_section.left_margin
        section.right_margin = source_section.right_margin

    print("\n✓ Copied margins from cover to skills matrix")


def merge_documents(cover_path, skills_path, output_path):
    """Main merge function"""
    print(f"\n{'='*60}")
    print(f"MERGING DOCUMENTS")
    print(f"{'='*60}")
    print(f"Cover: {cover_path}")
    print(f"Skills: {skills_path}")
    print(f"Output: {output_path}")
    print(f"{'='*60}")

    # 1. Load documents
    print("\n[1/5] Loading documents...")
    cover_doc = Document(cover_path)
    skills_doc = Document(skills_path)
    print("✓ Documents loaded")

    # 2. Clean empty paragraphs from skills matrix
    print("\n[2/5] Cleaning skills matrix...")
    clean_empty_paragraphs(skills_doc)

    # 3. Reset spacing
    print("\n[3/5] Resetting spacing...")
    reset_first_paragraph_spacing(skills_doc)

    # 4. Copy margins
    print("\n[4/5] Copying margins...")
    copy_margins(skills_doc, cover_doc)

    # 5. Merge with docxcompose
    print("\n[5/5] Merging with docxcompose...")

    # Use a section break instead of a paragraph with a page break
    # This is a cleaner and more reliable way to force a new page
    last_section = cover_doc.sections[-1]
    last_section.start_type = WD_SECTION.NEW_PAGE

    composer = Composer(cover_doc)
    composer.append(skills_doc)
    composer.save(output_path)
    print(f"✓ Saved to {output_path}")

    print(f"\n{'='*60}")
    print("MERGE COMPLETE")
    print(f"{'='*60}")
    print("\n✅ SUCCESS:")
    print("The vertical gap issue on page 2 should now be fixed.")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    if len(sys.argv) != 4:
        print("Usage: python3 test_merge_simple.py cover.docx skills_matrix.docx output.docx")
        sys.exit(1)

    cover_path = sys.argv[1]
    skills_path = sys.argv[2]
    output_path = sys.argv[3]

    merge_documents(cover_path, skills_path, output_path)
