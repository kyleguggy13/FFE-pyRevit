### v1.9 - 12.16.2026
- Safe Mode is easier to spot: a solid red banner shows the missing-key count and resolution progress, and Model Issues opens automatically once per scan.
- Added `Use Family Type for all` to resolve every missing Generic Annotation key in one undoable step.
- Model Issues marks resolved cards, shows `X of Y resolved`, and jumps to the next unresolved card.
- Keynotes added from family types go into their `##.##` division automatically; other keys go into a new `DIVISION 00 NO DIVISION` for miscellaneous keynotes.

### v1.7 - 10.06.2026
- Model-stored library UUIDs preserve associations across renames, moves, and storage conversions.
- Text File to Generic Annotation Only conversion reuses the existing Supabase library.
- Added user-entered renumbering for duplicate Generic Annotation keys and direct type-name repairs.
- New project setup can merge or remove existing Generic Annotation keynotes.

### v1.3 - 09.16.2026
- Added Supabase annotation libraries and Supabase template setup.

### v1.2 - 07.30.2026
- Marked keynotes placed in other Revit models that share the library.

### v1.0 - 07.22.2026
- Added bounded undo/redo history for unsaved keynote edits.
- Graduating to v1.0 with a stable feature set and improved performance.

### v0.17 - 07.15.2026
- Added automatic keynote analytics collection when the manager opens.

### v0.16 - 07.14.2026
- Added note promotion and parent menus with safe demotion and subnote-aware deletion.

### v0.15 - 07.14.2026
- Added per-row ellipsis actions for copying, deleting, moving, sequencing, and uppercasing notes.

### v0.14 - 07.10.2026
- Added per-keynote family type/text file conflict resolution in Safe Mode.

### v0.13 - [06.12.2026]
- Added automatic model health scan and Safe Mode.

### v0.12 - 06.10.2026
- Added placement filter and collapsible division panel.

- [06.09.2026] - v0.11 Made Place As persist across sessions.
- [06.03.2026] - v0.10 Added Analytics tracking for keynote manager usage and errors.
- [06.02.2026] - v0.9 Applied the standard leader arrowhead to Generic Annotation keynote types.
- [06.02.2026] - v0.8 Added Generic Annotation keynote placement and type synchronization.
- [05.29.2026] - v0.7 Improved error handling and improved UI
- [05.27.2026] - v0.6 Added row-level locking with Supabase to prevent concurrent edit conflicts.
- [05.26.2026] - v0.5 Added in-place shared-file concurrent editing with Supabase/Postgres mirroring.
- [05.21.2026] - v0.4 Updated UI styles and layout, and added more robust file encoding detection and handling.
- [05.20.2026] - v0.3 Made window stay on top of Revit and show in taskbar to prevent it from getting lost behind the main UI.
- [05.20.2026] - v0.2 Refactor to support future features and simplify code maintenance.
- [05.19.2026] - v0.1 WebView2 keynote manager