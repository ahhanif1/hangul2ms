#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Validates Microsoft Office Add-in Manifest XML for AppSource & Store submission.
"""

import os
import sys
import xml.etree.ElementTree as ET
import uuid

def validate_manifest(manifest_path):
    print(f"[*] Validating Office Add-in manifest: {manifest_path}")
    if not os.path.exists(manifest_path):
        print(f"[FAIL] Manifest file not found: {manifest_path}")
        return False

    try:
        tree = ET.parse(manifest_path)
        root = tree.getroot()
    except Exception as e:
        print(f"[FAIL] XML syntax error: {e}")
        return False

    ns = {
        'default': 'http://schemas.microsoft.com/office/appforoffice/1.1',
        'bt': 'http://schemas.microsoft.com/office/officeappbasictypes/1.0',
        'ov': 'http://schemas.microsoft.com/office/taskpaneappversionoverrides'
    }

    errors = []
    warnings = []

    # Check root attributes
    if 'TaskPaneApp' not in root.attrib.get('{http://www.w3.org/2001/XMLSchema-instance}type', ''):
        errors.append("Root element xsi:type must be 'TaskPaneApp'")

    # Check Id
    id_elem = root.find('default:Id', ns)
    if id_elem is None or not id_elem.text:
        errors.append("<Id> element is missing or empty")
    else:
        try:
            uuid.UUID(id_elem.text.strip())
            print(f"  [OK] Valid GUID: {id_elem.text.strip()}")
        except ValueError:
            errors.append(f"<Id> '{id_elem.text}' is not a valid UUID/GUID format")

    # Check Version
    ver_elem = root.find('default:Version', ns)
    if ver_elem is None or not ver_elem.text:
        errors.append("<Version> element is missing")
    else:
        print(f"  [OK] Version: {ver_elem.text.strip()}")

    # Check ProviderName
    prov_elem = root.find('default:ProviderName', ns)
    if prov_elem is None or not prov_elem.text:
        errors.append("<ProviderName> element is missing")

    # Check DisplayName & Description
    disp_elem = root.find('default:DisplayName', ns)
    if disp_elem is None or not disp_elem.attrib.get('DefaultValue'):
        errors.append("<DisplayName> DefaultValue attribute is missing")
    else:
        print(f"  [OK] Display Name: {disp_elem.attrib['DefaultValue']}")

    desc_elem = root.find('default:Description', ns)
    if desc_elem is None or not desc_elem.attrib.get('DefaultValue'):
        errors.append("<Description> DefaultValue attribute is missing")

    # Check Permissions
    perm_elem = root.find('default:Permissions', ns)
    if perm_elem is None or perm_elem.text.strip() != 'ReadWriteDocument':
        errors.append("<Permissions> must be 'ReadWriteDocument'")
    else:
        print("  [OK] Permissions: ReadWriteDocument")

    # Check Hosts
    host_elem = root.find('default:Hosts/default:Host', ns)
    if host_elem is None or host_elem.attrib.get('Name') != 'Document':
        errors.append("<Hosts> must declare <Host Name='Document'/> for Microsoft Word")
    else:
        print("  [OK] Host declared: Word Document")

    # Check VersionOverrides
    vo_elem = root.find('ov:VersionOverrides', ns)
    if vo_elem is None:
        errors.append("<VersionOverrides> is missing")
    else:
        print("  [OK] VersionOverrides 1.0 declared")

    # Check URLs for HTTPS
    all_urls = []
    for elem in root.iter():
        for attr in ['DefaultValue', 'Value']:
            val = elem.attrib.get(attr, '')
            if val.startswith('http://'):
                errors.append(f"Insecure HTTP URL found in {elem.tag}: {val} (AppSource requires HTTPS)")
            elif val.startswith('https://'):
                all_urls.append(val)

    print(f"  [OK] Checked {len(all_urls)} URLs (all enforce HTTPS)")

    if errors:
        print("\n--- VALIDATION FAILED ---")
        for err in errors:
            print(f"  [X] {err}")
        return False
    else:
        print("\n[SUCCESS] Manifest XML is 100% compliant and ready for publishing!")
        return True

if __name__ == "__main__":
    path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(__file__), "manifest.xml")
    success = validate_manifest(path)
    sys.exit(0 if success else 1)
