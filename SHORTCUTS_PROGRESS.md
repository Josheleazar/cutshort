# Excel Shortcuts — Implementation Progress

## Architecture Overview

```
┌─────────────────────────────────────────────────────────────┐
│  manifest.xml                                               │
│  ├── ExtendedOverrides ──► shortcuts.json  (key bindings)   │
│  └── SharedRuntime / long-lived runtime                     │
├─────────────────────────────────────────────────────────────┤
│  commands.ts                                                │
│  └── Office.actions.associate("actionId", handlerFn)        │
├─────────────────────────────────────────────────────────────┤
│  excelActions.ts                                            │
│  └── ~80 handler functions using Excel JavaScript API       │
├─────────────────────────────────────────────────────────────┤
│  ShortcutManager.tsx                                        │
│  └── Office.actions.replaceShortcuts (runtime remapping)    │
└─────────────────────────────────────────────────────────────┘
```

---

## Phase 1: Foundation

- [x] **1.1 — Create `shortcuts.json`**
  Map all custom shortcut combos to action IDs. Served from `/shortcuts.json` via webpack dev server.

- [x] **1.2 — Create `src/taskpane/excelActions.ts`**
  Implemented View actions (zoomIn, zoomOut, toggleGridlines, hidePageBreaks) plus 10 pre-existing actions (bold, italic, underline, insertTable, autoFitColumns, clearFormatting, insertSumFormula, applyPercentageFormat, applyCurrencyFormat, toggleWrapText).

- [x] **1.3 — Update `src/commands/commands.ts`**
  Registered View action IDs alongside existing registrations.

- [x] **1.4 — Build & validate**
  ✅ Webpack builds clean. ✅ Unit tests pass. ✅ Code review clean. ✅ Manifest validates.

---

## Phase 2: Action Implementations (by Category)

### [ ] 2.1 — Modeling (4 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `fastFillRight` | Ctrl+Shift+R | |
| `fastFillDown` | Ctrl+Shift+D | |
| `errorWrap` | Ctrl+Alt+Shift+V | |
| `simplifyFormula` | ↻ no default shortcut | ⚠️ Shared Ctrl+Alt+Shift+V with errorWrap. Needs unique key assignment. |

### [ ] 2.2 — Paste (3 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `pasteInsert` | Ctrl+Alt+I | |
| `pasteDuplicate` | Ctrl+Alt+D | |
| `pasteTranspose` | Ctrl+Alt+T | |

### [ ] 2.3 — Auditing (6 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `proPrecedents` | Ctrl+Shift+[ | |
| `proDependents` | Ctrl+Shift+] | |
| `showAllPrecedents` | Ctrl+Alt+Shift+[ | |
| `showAllDependents` | Ctrl+Alt+Shift+] | |
| `clearArrows` | Ctrl+Alt+Shift+O | |
| `unformulas` | Ctrl+Alt+Shift+Q | |

### [ ] 2.4 — View (4 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `zoomIn` | Ctrl+Alt+Shift+= | |
| `zoomOut` | Ctrl+Alt+Shift+- | |
| `toggleGridlines` | Ctrl+Alt+Shift+G | |
| `hidePageBreaks` | Ctrl+Alt+Shift+B | |

### [ ] 2.5 — Rows & Columns (10 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `rowHeightCycle` | Ctrl+Shift+PageUp | ⚠️ PgUp→PageUp for Office parser compatibility |
| `columnWidthCycle` | Ctrl+Shift+PageDown | ⚠️ PgDn→PageDown for Office parser compatibility |
| `groupRow` | ↻ no default shortcut | ⚠️ Shared Ctrl+Shift+PageUp with rowHeightCycle. Needs unique key. |
| `groupColumn` | ↻ no default shortcut | ⚠️ Shared Ctrl+Shift+PageDown with columnWidthCycle. Needs unique key. |
| `ungroupRow` | Ctrl+Shift+Up | |
| `ungroupColumn` | Ctrl+Shift+Down | |
| `expandAllRows` | Ctrl+Shift++ | ⚠️ `+` is the delimiter char — may need `Ctrl+Shift+=` as fallback |
| `collapseAllRows` | Ctrl+Shift+- | |
| `expandAllColumns` | ↻ no default shortcut | ⚠️ Shared Ctrl+Shift++ with expandAllRows. Needs unique key. |
| `collapseAllColumns` | ↻ no default shortcut | ⚠️ Shared Ctrl+Shift+- with collapseAllRows. Needs unique key. |

### [ ] 2.6 — Export (4 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `exportMatchWidth` | Ctrl+Alt+Shift+Left | |
| `exportMatchHeight` | Ctrl+Alt+Shift+Down | |
| `exportMatchNone` | Ctrl+Alt+Shift+Right | |
| `exportMatchBoth` | Ctrl+Alt+Shift+Up | |

### [ ] 2.7 — Utilities & Other (5 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `quickSave` | Ctrl+Shift+S | |
| `quickSaveAll` | Ctrl+Alt+Shift+S | |
| `quickSaveAs` | Ctrl+Alt+Shift+F12 | |
| `quickSaveUp` | ↻ no default shortcut | ⚠️ Shared Ctrl+Alt+Shift+F12 with quickSaveAs. Needs unique key. |
| `deleteCommentsNotes` | Ctrl+Alt+Shift+D | |

### [ ] 2.8 — Numbers (9 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `generalNumberCycle` | Ctrl+Shift+1 | |
| `dateCycle` | Ctrl+Shift+2 | |
| `localCurrencyCycle` | Ctrl+Shift+3 | |
| `foreignCurrencyCycle` | Ctrl+Shift+4 | |
| `percentCycle` | Ctrl+Shift+5 | |
| `multipleCycle` | Ctrl+Shift+6 | |
| `binaryCycle` | Ctrl+Shift+7 | |
| `increaseDecimals` | Ctrl+Shift+8 | |
| `decreaseDecimals` | Ctrl+Shift+9 | |

### [ ] 2.9 — Colors (7 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `blueBlackToggle` | Ctrl+Shift+K | |
| `fontColorCycle` | Ctrl+Shift+X | |
| `fillColorCycle` | Ctrl+Alt+Shift+X | |
| `borderColorCycle` | Ctrl+Alt+Shift+A | |
| `autoColorSelection` | ↻ no default shortcut | ⚠️ Shared Ctrl+Alt+Shift+A with borderColorCycle. Needs unique key. |
| `autoColorSheet` | Ctrl+Alt+Shift+S | |
| `autoColorWorkbook` | Ctrl+Alt+Shift+W | |

### [x] 2.10 — Alignment (3 actions)
| Action ID | Shortcut | Status | Notes |
|-----------|----------|--------|-------|
| `centerCycle` | Ctrl+Shift+C | ✅ | 3-state: other→Center→CenterAcrossSelection→General |
| `horizontalCycle` | Ctrl+Shift+H | ✅ | 4-state: General→Left→Center→Right→General |
| `leftIndentCycle` | Ctrl+Shift+I | ✅ | 6-state: 0→1→2→3→4→5→0 |

### [ ] 2.11 — Borders (5 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `outsideBorderCycle` | Ctrl+Alt+Shift+7 | 🔀 **Merged:** outsideBorderCycle + noBorderCycle. Both on same key — cycling action includes "none" as terminal state. |
| `noBorderCycle` | 🔀 merged into outsideBorderCycle | See above. |
| `bottomBorderCycle` | ↻ no default shortcut | ⚠️ Shared Ctrl+Alt+Shift+Down with exportMatchHeight. Needs unique key. |
| `leftBorderCycle` | ↻ no default shortcut | ⚠️ Shared Ctrl+Alt+Shift+Left with exportMatchWidth. Needs unique key. |
| `rightBorderCycle` | ↻ no default shortcut | ⚠️ Shared Ctrl+Alt+Shift+Right with exportMatchNone. Needs unique key. |

### [ ] 2.12 — Fonts (3 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `fontSizeCycle` | Ctrl+Alt+Shift+G | 🔀 **Merged:** fontSizeCycle + increaseFont. Single cycling action handles both. |
| `increaseFont` | 🔀 merged into fontSizeCycle | See above. |
| `decreaseFont` | Ctrl+Alt+Shift+F | |

### [ ] 2.13 — Paintbrush (2 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `capturePaintbrush` | Ctrl+Alt+Shift+C | |
| `applyPaintbrush` | Ctrl+Alt+Shift+P | |

### [ ] 2.14 — Other Formatting (7 actions)
| Action ID | Shortcut | Notes |
|-----------|----------|-------|
| `underlineCycle` | Ctrl+Alt+Shift+U | |
| `lastCycle` | Ctrl+Alt+Shift+L | |
| `leaderDots` | ↻ no default shortcut | ⚠️ Shared Ctrl+Alt+Shift+L with lastCycle. Needs unique key. |
| `footnoteCycle` | Ctrl+Alt+Shift+F | 🔀 **Merged:** footnoteCycle + footnoteToggle. Cycling action includes toggle as a step. |
| `footnoteToggle` | 🔀 merged into footnoteCycle | See above. |
| `wrapText` | Ctrl+Alt+Shift+W | |
| `customCycles` | ↻ no default shortcut | ⚠️ `Ctrl+Alt+1-8` range notation is invalid for Office parser. Needs specific key(s). |

---

## Phase 3: Runtime Remapping

- [ ] **3.1 — Update ShortcutManager**
  Hook into save/override flow to call `Office.actions.replaceShortcuts` when user remaps a key combo.

- [ ] **3.2 — Sync custom overrides**
  On add-in load, restore user's custom key bindings from `localStorage` to `Office.actions.replaceShortcuts`.

---

## Phase 4: Polish & Validation

- [ ] **4.1 — Handle duplicate-key conflicts**
  Use `Office.actions.getShortcuts` to detect conflicts with other add-ins at runtime.

- [ ] **4.2 — Test all shortcuts end-to-end**
  Register each combo, press it in Excel, verify the expected action fires.

- [ ] **4.3 — Error handling audit**
  Ensure every action has try/catch with user-visible error feedback.

---

## Key Decisions & Notes

| Decision | Rationale |
|----------|-----------|
| **Merged: outsideBorderCycle + noBorderCycle** | "No border" is the natural terminal state of a border-style cycle. Single action cycles through styles including "none". |
| **Merged: fontSizeCycle + increaseFont** | A cycle through presets effectively increases font size before wrapping. Handled as one action. |
| **Merged: footnoteCycle + footnoteToggle** | Cycling includes toggle as a step. Single action is cleaner. |
| **PgUp→PageUp, PgDn→PageDown** | Office parser expects full key names (`PageUp`, `PageDown`, `PageUp`). |
| **`Ctrl+Shift++` / `Ctrl+Shift+-` kept as-is** | The `+` is the Office delimiter character. If these don't register, fallback is to use `Ctrl+Shift+=` (since `+` is `Shift+=` on US keyboards) and `Ctrl+Shift+-` (unambiguous). |
| **~10 actions with no default shortcut** | These had duplicate combos that were resolved by keeping the first-registered action. Can be assigned unique keys later via the UI edit functionality. |

## Legend

| Status | Meaning |
|--------|---------|
| [ ] | Not started |
| [/] | In progress |
| [x] | Complete |

---

*Last updated: May 27, 2026*
