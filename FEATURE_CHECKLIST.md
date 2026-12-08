# Feature Checklist

## Implemented
- [x] Slide Flow brand identity, responsive product homepage, Chrome app manifest, favicon, social preview, canonical metadata, structured data, robots.txt, and XML sitemap
- [x] Polished, dense Office-style ribbon with populated tool groups across all tabs
- [x] Desktop-class application shell with title bar, tabs, ribbon, canvas, thumbnails, properties, notes, and status bar
- [x] Object model for text, shapes, images, tables, charts, audio, and video
- [x] Slide creation, duplication, deletion, thumbnail selection and drag reorder
- [x] Selection, drag, eight-handle resize, copy, cut, paste, duplicate, delete, and z-order actions
- [x] Context-sensitive right-click menus and left-click selection quick toolbar
- [x] Undo and redo
- [x] Text editing and basic formatting
- [x] Theme application and background formatting
- [x] Slide transitions animate during slideshow playback; object animations attach to individual objects
- [x] Fullscreen slideshow navigation
- [x] Notes editing
- [x] Local autosave and recovery
- [x] Editable `.powr` JSON save/open
- [x] HTML presentation export
- [x] PNG export of the current slide
- [x] PDF export through browser print
- [x] Image, audio, video, table, chart, shape, text, and icon insertion
- [x] Find, replace, comment, statistics, and accessibility checks
- [x] Keyboard shortcuts and right-click context menu
- [x] Dark/light UI theme
- [x] Slide canvas auto-fits the available editor area without scrollbars; thumbnail pane can move left or right
- [x] Five complete slide themes in the Design ribbon and slide properties, with coordinated title/body fonts, backgrounds, color palettes, shapes, charts, and tables
- [x] Home slide-layout gallery with 12 editable layouts, preserving existing slide content and supporting picture placeholders
- [x] In-place previews for all supported slide transitions
- [x] Slide master controls
- [x] Browser media recording

## Limited or Requires Browser/Provider Support
- [ ] PPTX import/export: not implemented by this core build; format compatibility can be added with a dedicated PPTX library and test fixtures
- [ ] PDF import and advanced PDF conversion: browser printing is supported; parsing is not
- [ ] Video export: browser recording/MediaRecorder is not a presentation renderer
- [ ] Remove background: requires an image segmentation provider
- [ ] 3D models and SmartArt: no native browser object model
- [x] Groq-powered AI assistant: generate a complete, named, themed presentation with per-slide layouts; rewrite selected text, create outlines, and draft speaker notes
- [x] Groq API key and model settings are stored locally in the browser; a working network connection and user-provided Groq key are required
