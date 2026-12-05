# Pixel-Lineal
**VB6 Pixel Ruler & Screenshot Editor**

Many years ago, at the time of VB4, I developed a small application for my own use. Later I offered it as freeware on my homepage. Now I decided to release the source code for it. As I said, this is partly 20 years old and new source code from me, spiked with sources from different internet sources.

I personally still use the tool today, especially since I expanded it to a small image editor for screenshots in the meantime. What can be done with it can be seen in the online documentation. All images there were created with the pixel ruler. Also interesting for VB developers: There is only one `.exe` and no external OCX dependencies. Apart from the standard VB6 runtime and Windows API / GDI+ functions, everything is pure open VB6 source code.

* **Project Page:** [https://www.ww-a.de/pixellineal.html](https://www.ww-a.de/pixellineal.html)
* **Online Documentation:** [https://docs.ww-a.de/doku.php/pixellineal:start](https://docs.ww-a.de/doku.php/pixellineal:start)

---

## What's New in Version 4.0

* **High-DPI & Multi-Monitor Support:** Per-Monitor DPI awareness (`true/pm`) with dynamic scaling for the pixel ruler, magnifier (`frmMagGlass`), GDI+ vector arrows/legends, and menu icons across monitors with different DPI settings (100%, 125%, 150%+).
* **Enhanced Screenshot Capture:** Improved region capture (`frmCapture`) with multi-monitor support, keyboard fine-tuning, and seamless collage workflows directly into an open editor instance.
* **Advanced Clipboard & Image Insertion:** Floating paste layer (`picPaste`) with live GDI+ proportional scaling, non-proportional stretching, `Shift`-key cropping, drop-shadow options, and automatic canvas expansion while preserving existing image content.
* **Direct In-Place Text Tool:** Edit single- and multi-line annotations directly inside the image canvas without modal input dialogs, featuring live preview of font styles, background opacity, and border thickness.
* **Viewport Scrollbars & Mouse Wheel Support:** Smooth horizontal and vertical scrolling (`ucScrollbar`) for images larger than the editor window, including `Shift` + mouse wheel horizontal scrolling.
* **Print Preview & Print Dialog:** Dedicated live print preview (`frmPrintPreview`) showing physical paper dimensions, non-printable printer margins, fit-to-page or custom millimeter/percentage scaling, and native Windows printer setup (`PrintDlgA` / `CreateDC`).
* **Smartphone Image Transfer:** Receive screenshots or photos directly from a smartphone over the local Wi-Fi via an embedded VB6 HTTP server (`modHttpServer`) with QR code pairing (`modQRCodes`) — or via an optional PHP cloud relay fallback.

---

## Building from Source (VB6)

* **Requirements:** Microsoft Visual Basic 6.0 (SP6) on Windows. No third-party `.ocx` or `.dll` registrations are required.
* **File Encoding:** All VB6 source files (`.vbp`, `.frm`, `.bas`, `.cls`, `.ctl`) are stored in **Windows-1252 (ANSI)** with **CRLF** line endings so they can be opened and compiled directly in the VB6 IDE.
* **DPI Manifest:** The project includes the compiled resource file (`.res`) and manifest source (`.rc` / `.manifest`) for Per-Monitor DPI awareness.

---

## License & Third-Party Attributions

* **Pixel-Lineal:** Licensed under the [MIT License](LICENSE) — Copyright (c) 2026 WW-Anwendungsentwicklung (W. Wolf) ([https://www.ww-a.de](https://www.ww-a.de)).
* **Third-Party Components:** This repository includes open-source modules from third-party authors (such as `ucScrollbar`, `modQRCodes`, `mdBlurBitmap`, and `modMenuColor`). See [THIRD-PARTY-LICENSES.md](THIRD-PARTY-LICENSES.md) for full details and original license texts.
