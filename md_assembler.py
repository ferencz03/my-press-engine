# -*- coding: utf-8 -*-
"""
My Press Engine - Obsidian & Multi-File Markdown Assembler
Author: Ferencz Lazar-Mand
Year: 2026

Resolves Obsidian transclusions (![[File Name]]) recursively across project 
subfolders or combines multiple standalone .md files into a unified stream.
"""

import os
import re


def _find_markdown_file(base_dir, link_target):
    """
    Locates a target .md file relative to base_dir, current working directory,
    or recursively across subfolders (also handles accidental .md.md extensions).
    """
    clean_name = link_target.split('#')[0].split('|')[0].strip()
    base_clean = clean_name[:-3] if clean_name.lower().endswith('.md') else clean_name

    candidates = {
        f"{base_clean}.md".lower(),
        f"{base_clean}.md.md".lower(),
        clean_name.lower()
    }

    search_roots = [base_dir]
    cwd = os.getcwd()
    if os.path.abspath(cwd) != os.path.abspath(base_dir):
        search_roots.append(cwd)

    for root_dir in search_roots:
        for root, _, files in os.walk(root_dir):
            for f in files:
                if f.lower() in candidates:
                    return os.path.join(root, f)

    return None


def assemble_markdown_stream(file_paths, target_format="paperback_5x8", skip_front_matter_on_kindle=True):
    """
    Reads one or more .md files, resolves Obsidian transclusions (![[...]]),
    and returns a unified list of lines ready for semantic parsing.
    """
    unified_lines = []
    visited_files = set()

    def _read_recursive(current_path):
        abs_path = os.path.abspath(current_path)
        if abs_path in visited_files or not os.path.exists(abs_path):
            return
        visited_files.add(abs_path)

        base_dir = os.path.dirname(abs_path)
        filename_lower = os.path.basename(abs_path).lower()

        # Skip dedicated Front Matter files when compiling for Kindle if requested
        if target_format == "kindle" and skip_front_matter_on_kindle:
            if "front matter" in filename_lower or "front_matter" in filename_lower:
                return

        with open(abs_path, "r", encoding="utf-8") as f:
            lines = f.readlines()

        for line in lines:
            stripped = line.strip()
            # Detect Obsidian transclusion: ![[Some File]]
            transclusion_match = re.match(r'^!\[\[(.*?)\]\]$', stripped)
            if transclusion_match:
                link_target = transclusion_match.group(1)
                resolved_path = _find_markdown_file(base_dir, link_target)
                if resolved_path:
                    _read_recursive(resolved_path)
                else:
                    print(f"[WARNING] Obsidian link not found: {link_target}")
            else:
                unified_lines.append(line.rstrip('\r\n'))

    for path in file_paths:
        _read_recursive(path)

    return unified_lines
