# Ribbon Icon Design and Rendering Plan

Status: concept draft prepared; no existing icon artwork or Ribbon resource assignment has been changed.
Scope: visual refresh of the Word VSTO Ribbon while preserving the current control names, callbacks, layout behavior and user-authored icon concepts.

## 1. Source-backed baseline

- The Ribbon currently declares 28 buttons in `Ribbon1.Designer.cs`.
- The designer loads button images from `Ribbon1.resx` through strongly typed resource keys such as `btnConvert.Image`, `btnBnW.Image`, `btnTimes14.Image`, and `btnTimes13.Image`.
- Exactly four image resources are currently assigned in `Ribbon1.resx` (`btnConvert.Image`, `btnBnW.Image`, `btnTimes14.Image`, `btnTimes13.Image`); the remaining 24 buttons have no assigned image. The four existing owner-designed images were inspected from the embedded resource data and are preserved as visual references, not casually replaced.
- The current project uses classic VSTO / .NET Framework 4.8 and System.Drawing Bitmap resources. Keep that mechanism unless a separate compatibility-tested change is approved.

Completed for the first pass: all 28 buttons are inventoried in `resource/ribbon-icons/README.md`, including group, exact label, callback, image key and whether image/size/display properties are currently set. No ScreenTipText or SuperTip is assigned. The four existing images were visually inspected from their embedded resource data; final native/scaled comparison remains part of the Windows review. Do not infer icon appearance from resource key names.

## 2. Visual direction

Create one coherent icon family for administrative document work:
- clean, precise, professional, restrained; suitable for an official-document authoring tool;
- consistent stroke weight, corner radius, perspective and visual density;
- simple silhouettes with one clear focal action;
- avoid decorative gradients, tiny text, excessive shadows and overly detailed miniature documents;
- use a transparent background and a small controlled palette with strong contrast against Office light and dark Ribbon themes;
- preserve recognizable metaphors already established by owner-designed icons.

Use semantic categories to help scanning:
1. Text and typography: conversion, black/white, Times 13/14, spacing, indentation.
2. Date and signatures: date formats, signatory roles, one-row signature.
3. Page layout: page orientation, page setup, page numbering.
4. Document standards: Set All, Normal, official title, Style BCTK.
5. References: figure/table captions, future cross-reference and TOC tools.

## 3. Asset specifications

For each icon concept, prepare:
- large Ribbon asset: 32x32 px transparent PNG master;
- small Ribbon asset: 16x16 px derivative where a control is displayed small;
- optionally keep a 64x64 or vector working master outside the runtime resource set for future editing;
- crisp pixel alignment, no baked-in text, no opaque square background;
- verify legibility at actual Ribbon display size and Windows scaling settings.

The runtime assets should be imported as Bitmap resources into `Ribbon1.resx`; designer code should continue using resource keys. Do not hand-edit generated `Ribbon1.Designer.cs` for image assignment unless Visual Studio requires a controlled designer update.

## 4. Rendering workflow

1. Capture current Ribbon screenshots at 100%, 125%, 150% Windows scaling and record the existing button/group arrangement.
2. Export and archive current owner-designed icons unchanged.
3. Build a button-to-icon inventory and identify which buttons already have good artwork, which need a refresh, and which intentionally remain text-only.
4. Agree on one visual style using 3–5 representative concepts before rendering the full set.
5. Render icon concepts in small batches by semantic category; use a consistent grid, transparent background and identical visual language.
6. Review at 16x16 and 32x32 actual size. Reject assets that blur, lose contrast, or become ambiguous when reduced.
7. Import approved assets into `Ribbon1.resx` using Visual Studio resource tooling; preserve stable resource keys where possible.
8. Confirm `ShowImage`, `ControlSize`, labels, tooltips and accessibility text remain correct.
9. Build Debug/Release and inspect the live Ribbon in Word on the target Office installation.
10. Keep a before/after screenshot set and a resource inventory in the PR.

## 5. Acceptance criteria

- Existing owner-designed artwork is preserved unless the owner explicitly approves replacement.
- Every icon maps unambiguously to its button action.
- Related icons look like one family; unrelated categories remain visually distinguishable.
- No icon is blurry, clipped, stretched, or dependent on tiny embedded lettering.
- Light/dark Office themes and 100–150% scaling remain readable.
- No button callback, control identifier, tooltip, group order or behavior changes as an incidental result of icon work.
- Resource compilation and Word Ribbon rendering pass on the owner's Windows/Visual Studio environment.

## 6. Future icon backlog

- Complete: create a 28-button inventory and icon coverage matrix in `resource/ribbon-icons/README.md`.
- Drafted: produce five representative vector concepts and a style board; owner review is required before rendering the full icon batch.
- Render missing icons for existing buttons.
- Add icons for future TOC, List of Figures/Tables, Cross-reference, document preflight and diagnostics only when those features are implemented and their final command names are known.
- Consider a consistent light/dark theme asset strategy only if actual Office theme testing shows a need.

## 7. Explicit non-goals

- Do not replace the current icons wholesale.
- Do not rename Ribbon controls or change callbacks.
- Do not move Ribbon designer/resource files as part of ordinary feature-folder refactoring.
- Do not introduce an external icon font or runtime network dependency.
