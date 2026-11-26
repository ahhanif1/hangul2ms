#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Packages the Hangul HWP Word Add-in for publication to Microsoft AppSource / Partner Center.
Replaces localhost URLs with production URLs, validates schema, and generates the submission zip.
"""

import os
import sys
import zipfile
import shutil
from validate_manifest import validate_manifest

def package_add_in(production_url="https://your-production-domain.com", output_zip=None):
    base_dir = os.path.dirname(os.path.abspath(__file__))
    manifest_src = os.path.join(base_dir, "manifest.xml")
    package_dir = os.path.join(base_dir, "app_package")
    os.makedirs(package_dir, exist_ok=True)

    # Clean production URL
    production_url = production_url.rstrip("/")

    # Read base manifest
    with open(manifest_src, "r", encoding="utf-8") as f:
        content = f.read()

    # Replace localhost with production URL
    prod_content = content.replace("https://localhost:3000", production_url)

    prod_manifest_path = os.path.join(package_dir, "manifest.xml")
    with open(prod_manifest_path, "w", encoding="utf-8") as f:
        f.write(prod_content)

    print(f"[*] Generated production manifest targeting: {production_url}")

    # Validate production manifest
    if not validate_manifest(prod_manifest_path):
        print("[!] Validation failed. Please check production manifest.")
        return False

    # Create submission zip
    if output_zip is None:
        output_zip = os.path.join(base_dir, "HangulWordAddIn_AppSource_Package.zip")

    with zipfile.ZipFile(output_zip, "w", zipfile.ZIP_DEFLATED) as z:
        # Add manifest
        z.write(prod_manifest_path, "manifest.xml")
        # Add icons
        assets_dir = os.path.join(base_dir, "public", "assets")
        for icon in os.listdir(assets_dir):
            if icon.endswith(".png"):
                z.write(os.path.join(assets_dir, icon), f"assets/{icon}")

    print(f"\n[SUCCESS] Microsoft AppSource Submission Package created:")
    print(f"  -> {output_zip}")
    print("\nYou can upload this package directly to Microsoft Partner Center!")
    return True

if __name__ == "__main__":
    url = sys.argv[1] if len(sys.argv) > 1 else "https://your-domain.com"
    package_add_in(url)
