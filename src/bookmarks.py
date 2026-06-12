import re
from lxml import etree
from docx.enum.text import WD_COLOR_INDEX
from docx.text.run import Run

NAMESPACES = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
}

def merge_contiguous_runs(p_element):
    """
    Groups adjacent w:r elements in a paragraph and merges their text
    into the first run, removing the empty subsequent runs.
    Also handles contiguous runs inside w:hyperlink elements.
    Removes w:proofErr tags first to prevent them from splitting runs.
    Does NOT merge runs containing w:tab to preserve tab layout.
    """
    # Remove any w:proofErr elements first so they don't break contiguity
    for pe in p_element.xpath('.//w:proofErr'):
        pe.getparent().remove(pe)

    children = list(p_element)
    i = 0
    run_tag = f"{{{NAMESPACES['w']}}}r"
    hyperlink_tag = f"{{{NAMESPACES['w']}}}hyperlink"
    
    while i < len(children):
        child = children[i]
        if child.tag == run_tag:
            # Do not merge if this run contains a tab
            if child.find('w:tab', NAMESPACES) is not None:
                i += 1
                continue

            j = i + 1
            runs_to_merge = [child]
            while j < len(children):
                next_child = children[j]
                if next_child.tag != run_tag:
                    break
                # Do not merge next run if it contains a tab
                if next_child.find('w:tab', NAMESPACES) is not None:
                    break
                runs_to_merge.append(next_child)
                j += 1

            if len(runs_to_merge) > 1:
                first_r = child
                t_elements = first_r.findall('w:t', NAMESPACES)
                if not t_elements:
                    t_elem = etree.SubElement(first_r, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')
                    t_elem.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                else:
                    t_elem = t_elements[0]
                
                combined_text = ""
                for r in runs_to_merge:
                    for t in r.findall('w:t', NAMESPACES):
                        combined_text += t.text or ""
                
                t_elem.text = combined_text
                
                # Remove merged runs
                for r in runs_to_merge[1:]:
                    p_element.remove(r)
                children = list(p_element)
        elif child.tag == hyperlink_tag:
            merge_contiguous_runs(child)
        i += 1

def find_flags(doc):
    """
    Scans the document for {N_flag} patterns.
    Returns a list of tuples: (paragraph_object, flag_raw_text, flag_clean_name, segment_index)
    E.g. (p, '{1_depart}', '1_depart', 1)
    """
    # Pattern to match {1_depart} or {1_arrive } (allowing optional whitespace inside brackets)
    pattern = re.compile(r'\{(\s*(\d+)_([a-zA-Z_]+)\s*)\}')
    flags = []
    
    for p in doc.paragraphs:
        merge_contiguous_runs(p._p)
        text = p.text
        for match in pattern.finditer(text):
            raw_text = match.group(0) # '{1_depart}' or '{4_arrive }'
            clean_name = f"{match.group(2)}_{match.group(3)}" # '1_depart'
            segment = int(match.group(2))
            flags.append((p, raw_text, clean_name, segment))
            
    return flags

def get_next_bookmark_id(doc):
    """
    Finds the highest bookmark ID in the document and returns max + 1.
    """
    highest = -1
    for b_start in doc.element.xpath('.//w:bookmarkStart'):
        b_id_str = b_start.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}id')
        if b_id_str is not None:
            try:
                highest = max(highest, int(b_id_str))
            except ValueError:
                pass
    return highest + 1

def replace_flag_with_bookmark(p_element, flag_raw, bookmark_name, value, bookmark_id):
    """
    Replaces flag_raw (e.g. '{1_depart}') with value (e.g. 'ORD') inside the paragraph XML
    and wraps the value in a bookmark <w:bookmarkStart w:id="bookmark_id" w:name="bookmark_name"/>
    and <w:bookmarkEnd w:id="bookmark_id"/>.
    
    Preserves run formatting by copying properties of the original run.
    """
    # Locate the run element that contains flag_raw.
    # Note: We merged contiguous runs, so the flag should sit within a single run's w:t element.
    for r in p_element.xpath('.//w:r'):
        t_elem = r.find('w:t', NAMESPACES)
        if t_elem is not None and t_elem.text and flag_raw in t_elem.text:
            text = t_elem.text
            start_idx = text.find(flag_raw)
            end_idx = start_idx + len(flag_raw)
            
            # Split the run r. We will insert new sibling elements in its parent.
            parent = r.getparent()
            siblings = list(parent)
            r_idx = siblings.index(r)
            
            # Create sub-runs
            text_before = text[:start_idx]
            text_after = text[end_idx:]
            
            r_properties = r.find('w:rPr', NAMESPACES)
            
            inserted_elements = []
            
            # 1. Run before
            if text_before:
                r_before = etree.Element('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r')
                if r_properties is not None:
                    r_before.append(etree.fromstring(etree.tostring(r_properties)))
                t_before = etree.SubElement(r_before, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')
                t_before.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                t_before.text = text_before
                inserted_elements.append(r_before)
                
            # 2. Bookmark Start
            bm_start = etree.Element('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}bookmarkStart')
            bm_start.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}id', str(bookmark_id))
            bm_start.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}name', bookmark_name)
            inserted_elements.append(bm_start)
            
            # 3. Value Run
            r_val = etree.Element('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r')
            if r_properties is not None:
                r_val.append(etree.fromstring(etree.tostring(r_properties)))
            t_val = etree.SubElement(r_val, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')
            t_val.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            t_val.text = value
            inserted_elements.append(r_val)
            
            # 4. Bookmark End
            bm_end = etree.Element('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}bookmarkEnd')
            bm_end.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}id', str(bookmark_id))
            inserted_elements.append(bm_end)
            
            # 5. Run after
            if text_after:
                r_after = etree.Element('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r')
                if r_properties is not None:
                    r_after.append(etree.fromstring(etree.tostring(r_properties)))
                t_after = etree.SubElement(r_after, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')
                t_after.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                t_after.text = text_after
                inserted_elements.append(r_after)
                
            # Replace original r with inserted_elements
            for elem in reversed(inserted_elements):
                parent.insert(r_idx, elem)
            parent.remove(r)
            return True
            
    return False

def read_bookmark(doc, name):
    """
    Reads the text content of a bookmark by name.
    Collects text of w:t inside w:r elements that lie between w:bookmarkStart and w:bookmarkEnd.
    """
    start_nodes = doc.element.xpath(f'//w:bookmarkStart[@w:name="{name}"]')
    if not start_nodes:
        return None
    
    start_node = start_nodes[0]
    bm_id = start_node.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}id')
    
    all_elements = doc.element.xpath('//*')
    try:
        start_idx = all_elements.index(start_node)
    except ValueError:
        return None
        
    end_nodes = doc.element.xpath(f'//w:bookmarkEnd[@w:id="{bm_id}"]')
    if not end_nodes:
        return None
    end_node = end_nodes[0]
    try:
        end_idx = all_elements.index(end_node)
    except ValueError:
        return None
        
    text = ""
    # Collect text from w:t inside w:r that are between start_idx and end_idx
    run_tag = f"{{{NAMESPACES['w']}}}r"
    for idx in range(start_idx + 1, end_idx):
        elem = all_elements[idx]
        if elem.tag == run_tag:
            for t in elem.findall('w:t', NAMESPACES):
                text += t.text or ""
                
    return text

def write_bookmark_single(doc, name, value, highlight_if_changed=True):
    """
    Writes a new value into a single bookmark, replacing its contents and optionally highlighting it.
    """
    previous_val = read_bookmark(doc, name)
    is_placeholder = previous_val and previous_val.startswith('{') and previous_val.endswith('}')
    should_highlight = highlight_if_changed and previous_val is not None and previous_val != value and not is_placeholder

    start_nodes = doc.element.xpath(f'//w:bookmarkStart[@w:name="{name}"]')
    if not start_nodes:
        return False
    
    start_node = start_nodes[0]
    bm_id = start_node.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}id')
    
    end_nodes = doc.element.xpath(f'//w:bookmarkEnd[@w:id="{bm_id}"]')
    if not end_nodes:
        return False
    end_node = end_nodes[0]
    
    # We find all elements in the document
    all_elements = doc.element.xpath('//*')
    try:
        start_idx = all_elements.index(start_node)
        end_idx = all_elements.index(end_node)
    except ValueError:
        return False
        
    # Find the runs between start and end
    runs_between = []
    run_tag = f"{{{NAMESPACES['w']}}}r"
    for idx in range(start_idx + 1, end_idx):
        elem = all_elements[idx]
        if elem.tag == run_tag:
            runs_between.append(elem)
            
    first_r = None
    if not runs_between:
        # If there are no runs between them, create a new run right after start_node
        parent = start_node.getparent()
        s_idx = list(parent).index(start_node)
        r_val = etree.Element('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r')
        t_val = etree.SubElement(r_val, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')
        t_val.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t_val.text = value
        parent.insert(s_idx + 1, r_val)
        first_r = r_val
    else:
        # Re-use the first run, update its text, and delete the rest
        first_r = runs_between[0]
        t_elements = first_r.findall('w:t', NAMESPACES)
        if not t_elements:
            t_val = etree.SubElement(first_r, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')
            t_val.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        else:
            t_val = t_elements[0]
            
        t_val.text = value
        
        # Remove any other w:t or runs in between
        for r in runs_between[1:]:
            r.getparent().remove(r)
            
    # Apply highlight if it changed from a non-placeholder value
    if first_r is not None:
        run_obj = Run(first_r, doc)
        if should_highlight:
            run_obj.font.highlight_color = WD_COLOR_INDEX.YELLOW
        else:
            run_obj.font.highlight_color = None
            
    return True

def write_bookmark(doc, name, value, highlight_if_changed=True):
    """
    Writes a new value into an existing bookmark, supporting both the primary bookmark
    and any duplicate bookmarks with numerical suffixes (e.g. name_2, name_3).
    """
    matched_names = []
    for bm in doc.element.xpath('//w:bookmarkStart'):
        bm_name = bm.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}name')
        if bm_name == name or (bm_name and bm_name.startswith(f"{name}_") and bm_name[len(name)+1:].isdigit()):
            matched_names.append(bm_name)
            
    if not matched_names:
        return False
        
    success = False
    for bm_name in sorted(matched_names):
        if write_bookmark_single(doc, bm_name, value, highlight_if_changed):
            success = True
            
    return success

