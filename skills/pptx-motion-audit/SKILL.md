---
name: pptx-motion-audit
description: Inspect a local PPTX for authored Morph transitions, explicitly paired objects, animation timing targets, and embedded media relationships. Use for preflight or diagnosing missing PPTX animations. Do not use it to edit, render, or certify playback.
---

1. Resolve the authorized local PPTX and keep it unchanged. Run `python scripts/audit.py INPUT.pptx` with the script path relative to this skill. Add `--require-morph` only if the expected output must contain at least one Morph.
2. Read JSON even if the exit status is 2. Refer to reported **slide order**, not `slideN.xml` numbers. Separate broken relationships from warnings such as duplicate explicit names, different object types, and external media links.
3. A Morph element proves authored structure only. A same-name/same-type `!!` pair is an explicit matching candidate, not proof of motion; no explicit pair does not rule out implicit matches. Media existence does not prove that the codec or autoplay works.
4. If playback matters, request or perform a separately authorized slideshow test in the intended PowerPoint or WPS environment. Do not modify the file, follow external relationships, or upload the PPTX for a structural audit.
