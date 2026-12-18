#!/usr/bin/env python3
# -*- coding: UTF-8 -*-
"""
Build script to package the Google Sheets Row 1 Verbalizer add-on
into a distributable .nvda-addon package.
"""

import os
import zipfile
import configparser

ADDON_DIR = os.path.dirname(os.path.abspath(__file__))
MANIFEST_PATH = os.path.join(ADDON_DIR, "manifest.ini")

def get_addon_metadata():
    cp = configparser.ConfigParser()
    with open(MANIFEST_PATH, "r", encoding="utf-8") as f:
        # manifest.ini doesn't have section headers by default in NVDA
        content = "[addon]\n" + f.read()
    cp.read_string(content)
    name = cp.get("addon", "name").strip(' "')
    version = cp.get("addon", "version").strip(' "')
    return name, version

def build_package():
    name, version = get_addon_metadata()
    output_filename = f"{name}-{version}.nvda-addon"
    output_path = os.path.join(ADDON_DIR, output_filename)

    included_dirs = ["globalPlugins", "doc"]
    included_files = ["manifest.ini"]

    print(f"Building {output_filename}...")
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as z:
        for f in included_files:
            full_path = os.path.join(ADDON_DIR, f)
            if os.path.exists(full_path):
                print(f"  Adding file: {f}")
                z.write(full_path, f)

        for d in included_dirs:
            full_dir = os.path.join(ADDON_DIR, d)
            if not os.path.exists(full_dir):
                continue
            for root, dirs, files in os.walk(full_dir):
                # Exclude __pycache__ and hidden directories
                dirs[:] = [sub for sub in dirs if sub != "__pycache__" and not sub.startswith(".")]
                for file in files:
                    if file.endswith(".pyc") or file.startswith("."):
                        continue
                    file_path = os.path.join(root, file)
                    arcname = os.path.relpath(file_path, ADDON_DIR)
                    print(f"  Adding file: {arcname}")
                    z.write(file_path, arcname)

    print(f"\nPackage successfully created: {output_path}")
    print(f"Size: {os.path.getsize(output_path)} bytes")
    return output_path

if __name__ == "__main__":
    build_package()
