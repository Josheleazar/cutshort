import * as React from "react";
import { useState, useCallback, useRef, useEffect } from "react";
import {
  makeStyles,
  tokens,
  Input,
} from "@fluentui/react-components";
import { SearchRegular, DismissRegular, ArrowUndoRegular } from "@fluentui/react-icons";
import ShortcutRow, { ConflictEntry } from "./ShortcutRow";

// ─── Inbuilt Shortcuts (categorized, read-only) ─────────────────
interface InbuiltCategory {
  category: string;
  items: { name: string; key: string }[];
}

const INBUILT_SHORTCUTS: InbuiltCategory[] = [
  {
    category: "Editing",
    items: [
      { name: "Cut", key: "Ctrl+X" },
      { name: "Copy", key: "Ctrl+C" },
      { name: "Paste", key: "Ctrl+V" },
      { name: "Paste special", key: "Ctrl+Alt+V" },
      { name: "Fill down", key: "Ctrl+D" },
      { name: "Fill right", key: "Ctrl+R" },
      { name: "Insert row", key: "Ctrl+Shift++" },
      { name: "Insert column", key: "Ctrl+Shift++" },
      { name: "Right click", key: "Shift+F10" },
      { name: "Insert worksheet", key: "Shift+F11" },
    ],
  },
  {
    category: "Formatting",
    items: [
      { name: "Format cells menu", key: "Ctrl+1" },
      { name: "Bold", key: "Ctrl+B" },
      { name: "Underline", key: "Ctrl+U" },
      { name: "Italic", key: "Ctrl+I" },
      { name: "Delete row/column", key: "Ctrl+-" },
      { name: "Number format", key: "Ctrl+Shift+1" },
      { name: "Date format", key: "Ctrl+Shift+3" },
      { name: "Currency format", key: "Ctrl+Shift+4" },
      { name: "Percent format", key: "Ctrl+Shift+5" },
      { name: "Outside border", key: "Ctrl+Shift+7" },
      { name: "Remove borders", key: "Ctrl+Shift+-" },
    ],
  },
  {
    category: "Navigation",
    items: [
      { name: "Move to last used cell", key: "Ctrl+End" },
      { name: "Select to last used cell", key: "Ctrl+Shift+End" },
      { name: "Move one screen up/down", key: "PageUp / PageDown" },
      { name: "Move one tab left/right", key: "Ctrl+PageUp / Ctrl+PageDown" },
      { name: "Select column", key: "Ctrl+Space" },
      { name: "Select row", key: "Shift+Space" },
      { name: "Name manager", key: "Ctrl+F3" },
    ],
  },
  {
    category: "Auditing",
    items: [
      { name: "Go to precedent cell", key: "Ctrl+[" },
      { name: "Return from precedent cell", key: "Ctrl+]" },
      { name: "Check row differences", key: "Ctrl+\\" },
      { name: "Check column differences", key: "Ctrl+Shift+|" },
      { name: "Go to special", key: "F5" },
    ],
  },
  {
    category: "Ribbon",
    items: [
      { name: "Show/hide ribbon", key: "Ctrl+F1" },
      { name: "Show accelerator keys", key: "Alt" },
    ],
  },
  {
    category: "File",
    items: [
      { name: "Save", key: "Ctrl+S" },
      { name: "Save as", key: "F12" },
      { name: "Print", key: "Ctrl+P" },
      { name: "Close file", key: "Ctrl+F4" },
      { name: "Close all Excel files", key: "Ctrl+Alt+F4" },
    ],
  },
  {
    category: "Other",
    items: [
      { name: "Autosum", key: "Alt+=" },
      { name: "Enter date", key: "Ctrl+;" },
      { name: "Enter time", key: "Ctrl+Shift+:" },
    ],
  },
  {
    category: "Inside Cell",
    items: [
      { name: "Confirm change in a cell", key: "Enter" },
      { name: "Cancel cell entry and exit", key: "Esc" },
      { name: "Accept autocomplete", key: "Tab" },
      { name: "Insert line break", key: "Alt+Enter" },
      { name: "Select", key: "Shift+Arrow Keys" },
      { name: "Select Sections", key: "Ctrl+Shift+Arrow Keys" },
      { name: "Toggle edit mode", key: "F2" },
      { name: "Paste name into cell", key: "F3" },
      { name: "Lock cell references", key: "F4" },
    ],
  },
  {
    category: "Other Navigation",
    items: [
      { name: "Repeat last action", key: "F4" },
      { name: "Go to command", key: "Ctrl+G" },
      { name: "Calculate workbook", key: "F9" },
      { name: "Go to cell A1", key: "Ctrl+Home" },
      { name: "Go to end of used range", key: "Ctrl+End" },
      { name: "Go to beginning of row", key: "Home" },
      { name: "Next workbook", key: "Ctrl+Tab" },
    ],
  },
  {
    category: "Data Editing",
    items: [
      { name: "Find", key: "Ctrl+F" },
      { name: "Replace", key: "Ctrl+H" },
      { name: "Undo", key: "Ctrl+Z" },
      { name: "Redo", key: "Ctrl+Y" },
      { name: "Select all", key: "Ctrl+A" },
    ],
  },
];

// Build flat lookup maps from categorized inbuilt data
function buildInbuiltLookup() {
  const keys: Record<string, string> = {};
  const names: Record<string, string> = {};
  INBUILT_SHORTCUTS.forEach((cat, ci) => {
    cat.items.forEach((item, ii) => {
      const id = `i-${ci}-${ii}`;
      keys[id] = item.key;
      names[id] = item.name;
    });
  });
  return { keys, names };
}

const INBUILT_LOOKUP = buildInbuiltLookup();

// ─── Custom Shortcut Data (categorized) ───────────────────────────
interface CustomShortcutItem {
  name: string;
  key: string;
}

interface CustomShortcutCategory {
  category: string;
  items: CustomShortcutItem[];
}

const CUSTOM_SHORTCUTS: CustomShortcutCategory[] = [
  {
    category: "Modeling",
    items: [
      { name: "Fast Fill Right", key: "Ctrl+Shift+R" },
      { name: "Fast Fill Down", key: "Ctrl+Shift+D" },
      { name: "Error Wrap", key: "Ctrl+Alt+Shift+V" },
      { name: "Simplify Formula", key: "Ctrl+Alt+Shift+V" },
    ],
  },
  {
    category: "Paste",
    items: [
      { name: "Paste Insert", key: "Ctrl+Alt+I" },
      { name: "Paste Duplicate", key: "Ctrl+Alt+D" },
      { name: "Paste Transpose", key: "Ctrl+Alt+T" },
    ],
  },
  {
    category: "Auditing",
    items: [
      { name: "Pro Precedents", key: "Ctrl+Shift+[" },
      { name: "Pro Dependents", key: "Ctrl+Shift+]" },
      { name: "Show All Precedents", key: "Ctrl+Alt+Shift+[" },
      { name: "Show All Dependents", key: "Ctrl+Alt+Shift+]" },
      { name: "Clear Arrows", key: "Ctrl+Alt+Shift+O" },
      { name: "Unformulas", key: "Ctrl+Alt+Shift+Q" },
    ],
  },
  {
    category: "View",
    items: [
      { name: "Zoom In", key: "Ctrl+Alt+Shift+=" },
      { name: "Zoom Out", key: "Ctrl+Alt+Shift+-" },
      { name: "Toggle Gridlines", key: "Ctrl+Alt+Shift+G" },
      { name: "Hide Page Breaks", key: "Ctrl+Alt+Shift+B" },
    ],
  },
  {
    category: "Rows & Columns",
    items: [
      { name: "Row Height Cycle", key: "Ctrl+Shift+PgUp" },
      { name: "Column Width Cycle", key: "Ctrl+Shift+PgDn" },
      { name: "Group Row", key: "Ctrl+Shift+PgUp" },
      { name: "Group Column", key: "Ctrl+Shift+PgDn" },
      { name: "Ungroup Row", key: "Ctrl+Shift+Up" },
      { name: "Ungroup Column", key: "Ctrl+Shift+Down" },
      { name: "Expand All Rows", key: "Ctrl+Shift++" },
      { name: "Collapse All Rows", key: "Ctrl+Shift+-" },
      { name: "Expand All Columns", key: "Ctrl+Shift++" },
      { name: "Collapse All Columns", key: "Ctrl+Shift+-" },
    ],
  },
  {
    category: "Export",
    items: [
      { name: "Export Match Width", key: "Ctrl+Alt+Shift+Left" },
      { name: "Export Match Height", key: "Ctrl+Alt+Shift+Down" },
      { name: "Export Match None", key: "Ctrl+Alt+Shift+Right" },
      { name: "Export Match Both", key: "Ctrl+Alt+Shift+Up" },
    ],
  },
  {
    category: "Utilities & Other",
    items: [
      { name: "Quick Save", key: "Ctrl+Shift+S" },
      { name: "Quick Save All", key: "Ctrl+Alt+Shift+S" },
      { name: "Quick Save As", key: "Ctrl+Alt+Shift+F12" },
      { name: "Quick Save Up", key: "Ctrl+Alt+Shift+F12" },
      { name: "Delete Comments & Notes", key: "Ctrl+Alt+Shift+D" },
    ],
  },
  {
    category: "Numbers",
    items: [
      { name: "General Number Cycle", key: "Ctrl+Shift+1" },
      { name: "Date Cycle", key: "Ctrl+Shift+2" },
      { name: "Local Currency Cycle", key: "Ctrl+Shift+3" },
      { name: "Foreign Currency Cycle", key: "Ctrl+Shift+4" },
      { name: "Percent Cycle", key: "Ctrl+Shift+5" },
      { name: "Multiple Cycle", key: "Ctrl+Shift+6" },
      { name: "Binary Cycle", key: "Ctrl+Shift+7" },
      { name: "Increase Decimals", key: "Ctrl+Shift+8" },
      { name: "Decrease Decimals", key: "Ctrl+Shift+9" },
    ],
  },
  {
    category: "Colors",
    items: [
      { name: "Blue-Black Toggle", key: "Ctrl+Shift+K" },
      { name: "Font Color Cycle", key: "Ctrl+Shift+X" },
      { name: "Fill Color Cycle", key: "Ctrl+Alt+Shift+X" },
      { name: "Border Color Cycle", key: "Ctrl+Alt+Shift+A" },
      { name: "AutoColor Selection", key: "Ctrl+Alt+Shift+A" },
      { name: "AutoColor Sheet", key: "Ctrl+Alt+Shift+Y" },
      { name: "AutoColor Workbook", key: "Ctrl+Alt+Shift+N" },
    ],
  },
  {
    category: "Alignment",
    items: [
      { name: "Center Cycle", key: "Ctrl+Shift+C" },
      { name: "Horizontal Cycle", key: "Ctrl+Shift+H" },
      { name: "Left Indent Cycle", key: "Ctrl+Shift+I" },
    ],
  },
  {
    category: "Borders",
    items: [
      { name: "Bottom Border Cycle", key: "Ctrl+Alt+Shift+Down" },
      { name: "Left Border Cycle", key: "Ctrl+Alt+Shift+Left" },
      { name: "Right Border Cycle", key: "Ctrl+Alt+Shift+Right" },
      { name: "Outside Border Cycle", key: "Ctrl+Alt+Shift+7" },
      { name: "No Border Cycle", key: "Ctrl+Alt+Shift+7" },
    ],
  },
  {
    category: "Fonts",
    items: [
      { name: "Font Size Cycle", key: "Ctrl+Alt+Shift+Z" },
      { name: "Increase Font", key: "Ctrl+Alt+Shift+G" },
      { name: "Decrease Font", key: "Ctrl+Alt+Shift+F" },
    ],
  },
  {
    category: "Paintbrush",
    items: [
      { name: "Capture Paintbrush Style", key: "Ctrl+Alt+Shift+C" },
      { name: "Apply Paintbrush Style", key: "Ctrl+Alt+Shift+P" },
    ],
  },
  {
    category: "Other Formatting",
    items: [
      { name: "Underline Cycle", key: "Ctrl+Alt+Shift+U" },
      { name: "Last Cycle", key: "Ctrl+Alt+Shift+L" },
      { name: "Leader Dots", key: "Ctrl+Alt+Shift+L" },
      { name: "Footnote Cycle", key: "Ctrl+Alt+Shift+J" },
      { name: "Footnote Toggle", key: "Ctrl+Alt+Shift+F" },
      { name: "Wrap Text", key: "Ctrl+Alt+Shift+W" },
      { name: "Custom Cycles", key: "Ctrl+Alt+1-8" },
    ],
  },
];

// ─── Office action ID mapping ──────────────────────────────────────
// Maps ShortcutManager UI IDs (c-${categoryIndex}-${itemIndex}) to the
// Office action IDs defined in shortcuts.json. Only actions present in
// shortcuts.json can be rebound via Office.actions.replaceShortcuts().
const OFFICE_ACTION_MAP: Record<string, string> = {
  // Alignment (category 9)
  "c-9-0": "centerCycle",
  "c-9-1": "horizontalCycle",
  "c-9-2": "leftIndentCycle",
};

// ─── Default key bindings from shortcuts.json ─────────────────────
// Maps Office action IDs to their default key combinations as defined
// in shortcuts.json. Used when resetting a shortcut: Office.actions
// .replaceShortcuts() does not accept null for reverting; instead we
// must explicitly pass the original default key.
const DEFAULT_SHORTCUT_MAP: Record<string, string> = {
  centerCycle: "Ctrl+Shift+C",
  horizontalCycle: "Ctrl+Shift+H",
  leftIndentCycle: "Ctrl+Shift+I",
};

// ─── Conflict detection ───────────────────────────────────────────
function checkConflicts(
  editingId: string,
  newKey: string,
  customOverrides: Record<string, string>,
  inbuiltKeys: Record<string, string>
): ConflictEntry[] {
  const conflicts: ConflictEntry[] = [];
  const lowerKey = newKey.toLowerCase();

  // Check against Inbuilt shortcuts
  for (const [id, key] of Object.entries(inbuiltKeys)) {
    if (key.toLowerCase() === lowerKey) {
      const name = INBUILT_LOOKUP.names[id];
      if (name) {
        conflicts.push({ name, source: "Inbuilt" });
      }
    }
  }

  // Check against all other Custom shortcuts
  CUSTOM_SHORTCUTS.forEach((group, gi) => {
    group.items.forEach((item, ii) => {
      const id = `c-${gi}-${ii}`;
      if (id === editingId) return;
      const effectiveKey = customOverrides[id] ?? item.key;
      if (effectiveKey.toLowerCase() === lowerKey) {
        conflicts.push({ name: item.name, source: "Custom" });
      }
    });
  });

  return conflicts;
}

// ─── Styles ───────────────────────────────────────────────────────
const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    height: "100vh",
    backgroundColor: tokens.colorNeutralBackground2,
  },
  tabBar: {
    display: "flex",
    padding: "6px 8px 0",
    gap: "2px",
    backgroundColor: tokens.colorNeutralBackground1,
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  tab: {
    flex: 1,
    border: "none",
    background: "none",
    padding: "6px 12px",
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground3,
    cursor: "pointer",
    borderBottom: `2px solid transparent`,
    transition: "color 0.15s ease, border-color 0.15s ease",
    ":hover": {
      color: tokens.colorNeutralForeground1,
    },
  },
  tabActive: {
    flex: 1,
    border: "none",
    background: "none",
    padding: "6px 12px",
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorBrandForeground1,
    cursor: "pointer",
    borderBottom: `2px solid ${tokens.colorBrandForeground1}`,
  },
  searchBar: {
    margin: "6px 8px 0",
  },
  listContainer: {
    flex: 1,
    overflowY: "auto",
    backgroundColor: tokens.colorNeutralBackground1,
    margin: "4px 8px",
    borderRadius: tokens.borderRadiusMedium,
    boxShadow: tokens.shadow4,
  },
  categoryHeader: {
    display: "flex",
    alignItems: "center",
    padding: "4px 14px",
    minHeight: "26px",
    backgroundColor: tokens.colorNeutralBackground3,
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground2,
    textTransform: "uppercase",
    letterSpacing: "0.5px",
    position: "sticky" as const,
    top: 0,
    zIndex: 1,
  },
  toolbar: {
    display: "flex",
    alignItems: "center",
    justifyContent: "flex-end",
    padding: "4px 8px",
    gap: "4px",
  },
  resetAllBtn: {
    display: "flex",
    alignItems: "center",
    gap: "4px",
    border: "none",
    background: "none",
    padding: "3px 8px",
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground3,
    cursor: "pointer",
    borderRadius: tokens.borderRadiusSmall,
    transition: "color 0.15s ease, background-color 0.15s ease",
    ":hover": {
      color: tokens.colorStatusDangerForeground3,
      backgroundColor: tokens.colorNeutralBackground3,
    },
  },
  confirmBar: {
    display: "flex",
    alignItems: "center",
    justifyContent: "flex-end",
    gap: "6px",
    padding: "6px 8px",
    backgroundColor: tokens.colorStatusWarningBackground3,
    borderBottom: `1px solid ${tokens.colorStatusWarningForeground3}`,
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorStatusWarningForeground3,
  },
  confirmText: {
    flex: 1,
    fontWeight: tokens.fontWeightSemibold,
  },
  confirmBtn: {
    border: "none",
    padding: "3px 10px",
    borderRadius: tokens.borderRadiusSmall,
    fontWeight: tokens.fontWeightSemibold,
    cursor: "pointer",
    fontSize: tokens.fontSizeBase200,
  },
  confirmBtnYes: {
    backgroundColor: tokens.colorStatusDangerForeground3,
    color: tokens.colorNeutralForegroundInverted,
    ":hover": {
      opacity: 0.9,
    },
  },
  confirmBtnNo: {
    backgroundColor: tokens.colorNeutralBackground1,
    color: tokens.colorNeutralForeground1,
    ":hover": {
      backgroundColor: tokens.colorNeutralBackground3,
    },
  },
});

// ─── Component ────────────────────────────────────────────────────
const CUSTOM_STORAGE_KEY = "cutshort_custom_shortcuts";

function loadCustomShortcuts(): Record<string, string> {
  try {
    const raw = localStorage.getItem(CUSTOM_STORAGE_KEY);
    return raw ? JSON.parse(raw) : {};
  } catch {
    return {};
  }
}

function saveCustomShortcuts(map: Record<string, string>): void {
  try {
    localStorage.setItem(CUSTOM_STORAGE_KEY, JSON.stringify(map));
  } catch {
    // storage full or unavailable
  }
}

/**
 * Thin wrapper around Office.actions.replaceShortcuts that handles the
 * null-to-string cast (the runtime accepts null for "revert to default"
 * but the TypeScript typings don't yet include it).
 */
function replaceShortcuts(shortcuts: Record<string, string | null>): Promise<void> {
  // Office runtime DOES NOT accept null — passing null causes
  // "Cannot read properties of undefined (reading 'modifiers')".
  // Use the explicit default key from DEFAULT_SHORTCUT_MAP instead.
  // The `| null` in the type is kept for flexibility with getShortcuts()
  // return values.
  return Office.actions.replaceShortcuts(shortcuts as any);
}

/**
 * Detect whether a key-combination string uses the literal "+" key,
 * which causes parsing ambiguity because "+" is Office's delimiter.
 * Examples: "Ctrl++", "Ctrl+Shift++", "Ctrl+Shift+Alt++"
 */
function hasAmbiguousPlusKey(keyCombo: string): boolean {
  // Must end with "++" AND contain at least one additional "+" before
  // that to be a true ambiguous case (not just "++" alone).
  return keyCombo.endsWith("++") && keyCombo.lastIndexOf("+") !== keyCombo.indexOf("+");
}

/**
 * Normalize a key-combination string so that single-character symbols
 * that conflict with Office's key-name syntax are replaced with their
 * W3C/Office-compatible named equivalents. (The Office keyboard engine
 * may not recognise raw symbol characters like "[", "]", "=" as valid
 * key names.)  Alphanumeric keys and well-known named keys pass through
 * unchanged.
 */
function normalizeKeyComboForOffice(keyCombo: string): string {
  // Map of raw symbols → Office-accepted named key values.
  // These 3 are confirmed to work with the manifest shortcuts.json
  // parser.  For replaceShortcuts, they're believed safe (the API
  // rejects speculative names like Pipe, but may accept these).
  // DO NOT add unverified values (e.g. BraceLeft, Pipe, Colon) —
  // replaceShortcuts rejects them with InvalidArgument.
  const SYMBOL_MAP: Record<string, string> = {
    "[": "BracketLeft",
    "]": "BracketRight",
    "=": "Equal",
  };

  const parts = keyCombo.split("+");
  if (parts.length === 0) return keyCombo;

  const lastIdx = parts.length - 1;
  const mainKey = parts[lastIdx];

  // Only normalize single-character non-alphanumeric symbols (preserve
  // multi-char named keys like "PgUp", "Space", "BracketLeft", etc.)
  if (mainKey.length === 1 && /[^A-Za-z0-9]/.test(mainKey)) {
    const normalized = SYMBOL_MAP[mainKey];
    if (normalized) {
      parts[lastIdx] = normalized;
      console.log(
        "[Cutshort] normalizeKeyComboForOffice: mapped raw symbol",
        `"${mainKey}"`,
        "→",
        normalized
      );
      return parts.join("+");
    }
  }

  return keyCombo;
}

/**
 * Sync a single shortcut binding to Office's runtime keyboard engine.
 * Uses the Office.actions.replaceShortcuts API, which persists
 * per-user, per-platform. Logs success/failure so the user can verify
 * the rebinding took effect.
 *
 * Passing `null` for newKey will revert to the default key defined in
 * DEFAULT_SHORTCUT_MAP (the API does not accept null).
 */
function syncToOffice(uiId: string, newKey: string | null): void {
  const actionId = OFFICE_ACTION_MAP[uiId];
  if (!actionId) {
    console.warn("[Cutshort] syncToOffice: no Office actionId mapped for uiId", uiId);
    return;
  }

  try {
    if (typeof Office === "undefined" || !Office.actions?.replaceShortcuts) {
      console.warn(
        "[Cutshort] syncToOffice: Office.actions.replaceShortcuts unavailable. " +
          "Shortcut change saved to localStorage only — not synced to Office runtime."
      );
      return;
    }

    // Resolve null → default key (Office.actions.replaceShortcuts does
    // NOT accept null; it crashes with "Cannot read properties of
    // undefined (reading 'modifiers')").
    let resolvedKey = newKey;
    if (resolvedKey === null) {
      resolvedKey = DEFAULT_SHORTCUT_MAP[actionId];
      if (!resolvedKey) {
        console.warn(
          "[Cutshort] syncToOffice: no default key known for", actionId,
          "— cannot reset. Add it to DEFAULT_SHORTCUT_MAP."
        );
        return;
      }
    }

    // Reject key combos that use the literal "+" key, which causes
    // parser ambiguity ("+" is Office's delimiter).
    if (hasAmbiguousPlusKey(resolvedKey)) {
      console.warn(
        "[Cutshort] syncToOffice: refusing to bind",
        actionId,
        "→",
        resolvedKey,
        "— the '+' key cannot be used because '+' is Office's shortcut delimiter. " +
          "Please choose a different key."
      );
      return;
    }

    const label = resolvedKey === newKey ? resolvedKey : `${resolvedKey} (default)`;

    console.log("[Cutshort] syncToOffice: rebinding", actionId, "→", label);

    replaceShortcuts({ [actionId]: resolvedKey })
      .then(() => {
        console.log("[Cutshort] syncToOffice: ✓ successfully rebound", actionId, "→", label);
      })
      .catch((err: unknown) => {
        console.warn("[Cutshort] syncToOffice: ✗ FAILED to rebind", actionId, "→", label, "| error:", err);
      });
  } catch (err) {
    console.warn("[Cutshort] syncToOffice: exception:", err);
  }
}

/**
 * Revert all customised shortcuts to their manifest defaults.
 * Uses the explicit default keys from DEFAULT_SHORTCUT_MAP because
 * Office.actions.replaceShortcuts() does NOT accept null (attempting
 * to pass null triggers a "Cannot read properties of undefined"
 * error inside Office's key-parsing internals).
 */
function syncResetAllToOffice(uiIds: string[]): void {
  try {
    if (typeof Office === "undefined" || !Office.actions?.replaceShortcuts) {
      console.warn(
        "[Cutshort] syncResetAllToOffice: Office.actions.replaceShortcuts unavailable. " +
          "Resets saved to localStorage only — not synced to Office runtime."
      );
      return;
    }

    const shortcuts: Record<string, string> = {};
    for (const uiId of uiIds) {
      const actionId = OFFICE_ACTION_MAP[uiId];
      if (actionId && DEFAULT_SHORTCUT_MAP[actionId]) {
        shortcuts[actionId] = DEFAULT_SHORTCUT_MAP[actionId];
      }
    }

    const actionIds = Object.keys(shortcuts);
    if (actionIds.length > 0) {
      console.log(
        "[Cutshort] syncResetAllToOffice: reverting",
        actionIds.length,
        "shortcut(s) to defaults:",
        actionIds.join(", ")
      );

      replaceShortcuts(shortcuts as any)
        .then(() => {
          console.log(
            "[Cutshort] syncResetAllToOffice: ✓ successfully reverted",
            actionIds.length,
            "shortcut(s)"
          );
        })
        .catch((err: unknown) => {
          console.warn("[Cutshort] syncResetAllToOffice: ✗ FAILED to revert shortcuts:", err);
        });
    }
  } catch (err) {
    console.warn("[Cutshort] syncResetAllToOffice: exception:", err);
  }
}

/**
 * Load existing Office shortcut customizations and merge them into
 * localStorage. Called once on mount so that the UI reflects any
 * shortcuts the user customized in a previous session (Office
 * persists these per-user, per-platform).
 *
 * Returns the merged overrides object, or an empty object if Office
 * is unavailable or there are no saved customizations.
 */
async function loadOfficeShortcuts(
  existingOverrides: Record<string, string>
): Promise<Record<string, string>> {
  try {
    if (typeof Office === "undefined" || !Office.actions?.getShortcuts) {
      return existingOverrides;
    }

    const officeShortcuts = await Office.actions.getShortcuts();
    if (!officeShortcuts) {
      console.log("[Cutshort] loadOfficeShortcuts: no saved Office customizations found");
      return existingOverrides;
    }

    // Build reverse mapping: actionId → uiId
    const reverseMap: Record<string, string> = {};
    for (const [uiId, actionId] of Object.entries(OFFICE_ACTION_MAP)) {
      reverseMap[actionId] = uiId;
    }

    const merged = { ...existingOverrides };
    let changed = false;

    for (const [actionId, key] of Object.entries(officeShortcuts)) {
      const uiId = reverseMap[actionId];
      if (!uiId) continue;

      if (key === null) {
        // null means Office has reverted to default — remove our override
        if (uiId in merged) {
          delete merged[uiId];
          changed = true;
        }
      } else if (merged[uiId] !== key) {
        // Office has a custom shortcut — adopt it
        merged[uiId] = key;
        changed = true;
      }
    }

    if (changed) {
      saveCustomShortcuts(merged);
      console.log(
        "[Cutshort] loadOfficeShortcuts: ✓ merged",
        Object.keys(merged).length,
        "Office customizations into localStorage"
      );
    } else {
      console.log(
        "[Cutshort] loadOfficeShortcuts: ✓ no new Office customizations (localStorage has",
        Object.keys(existingOverrides).length,
        "overrides)"
      );
    }

    return merged;
  } catch (err) {
    console.warn("[Cutshort] Failed to load Office shortcuts:", err);
    return existingOverrides;
  }
}

const ShortcutManager: React.FC = () => {
  const styles = useStyles();
  const [activeTab, setActiveTab] = useState<"inbuilt" | "custom">("inbuilt");
  const [customOverrides, setCustomOverrides] = useState<Record<string, string>>(loadCustomShortcuts);
  const [officeLoaded, setOfficeLoaded] = useState(false);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [conflictInfo, setConflictInfo] = useState<{ conflicts: ConflictEntry[] } | null>(null);
  const [validationError, setValidationError] = useState<string | null>(null);
  const [searchQuery, setSearchQuery] = useState("");
  const [confirmReset, setConfirmReset] = useState(false);
  const searchRef = useRef<HTMLInputElement>(null);

  // On mount, pull existing Office shortcut customizations and merge
  // with localStorage so the UI reflects the authoritative state.
  useEffect(() => {
    let cancelled = false;
    loadOfficeShortcuts(loadCustomShortcuts()).then((merged) => {
      if (!cancelled) {
        setCustomOverrides(merged);
        setOfficeLoaded(true);
      }
    });
    return () => { cancelled = true; };
  }, []);

  const handleEdit = (id: string) => {
    setConflictInfo(null);
    setValidationError(null);
    setEditingId(id);
  };

  const handleSave = (id: string, newKey: string) => {
    // Reject key combos where the literal "+" is the target key.
    // "+" is Office's delimiter, so "Ctrl++", "Ctrl+Shift++", etc.
    // cause a parser ambiguity that forces an InvalidArgument error.
    // Show an inline error in the row and keep editing open so the
    // user can try a different key combo.
    if (hasAmbiguousPlusKey(newKey)) {
      console.warn(
        "[Cutshort] Cannot bind",
        newKey,
        "— the '+' key cannot be used as the target key because '+' is Office's shortcut delimiter. Please choose a different key."
      );
      setValidationError(
        "The '+' key can't be used as a shortcut target — please try a different key"
      );
      setConflictInfo(null);
      return;
    }

    // Clear any previous validation error on retry
    setValidationError(null);

    // Normalize raw symbols → Office-compatible named values BEFORE
    // saving to localStorage so both stores stay in sync.  (Office's
    // keyboard engine may not recognise raw symbols like "{", "|", ":")
    const normalizedKey = normalizeKeyComboForOffice(newKey);

    const conflicts = checkConflicts(id, normalizedKey, customOverrides, INBUILT_LOOKUP.keys);
    if (conflicts.length === 0) {
      const next = { ...customOverrides, [id]: normalizedKey };
      setCustomOverrides(next);
      saveCustomShortcuts(next);
      syncToOffice(id, normalizedKey);
      setEditingId(null);
      setConflictInfo(null);
    } else {
      setConflictInfo({ conflicts });
    }
  };

  const handleSaveConfirm = (id: string, newKey: string) => {
    // Normalize before saving (same rationale as handleSave)
    const normalizedKey = normalizeKeyComboForOffice(newKey);
    const next = { ...customOverrides, [id]: normalizedKey };
    setCustomOverrides(next);
    saveCustomShortcuts(next);
    syncToOffice(id, normalizedKey);
    setEditingId(null);
    setConflictInfo(null);
  };

  const handleCancel = () => {
    setEditingId(null);
    setConflictInfo(null);
    setValidationError(null);
  };

  const handleReset = (id: string) => {
    const next = { ...customOverrides };
    delete next[id];
    setCustomOverrides(next);
    saveCustomShortcuts(next);
    syncToOffice(id, null);
  };

  const handleResetAllClick = () => {
    setConfirmReset(true);
  };

  const handleResetAllConfirm = () => {
    const overriddenIds = Object.keys(customOverrides);
    setCustomOverrides({});
    saveCustomShortcuts({});
    syncResetAllToOffice(overriddenIds);
    setEditingId(null);
    setConflictInfo(null);
    setConfirmReset(false);
  };

  const handleResetAllCancel = () => {
    setConfirmReset(false);
  };

  const getShortcutKey = (id: string, defaultKey: string): string => {
    return customOverrides[id] ?? defaultKey;
  };

  const matchesSearch = useCallback(
    (name: string, key: string) => {
      if (!searchQuery.trim()) return true;
      const q = searchQuery.toLowerCase();
      return name.toLowerCase().includes(q) || key.toLowerCase().includes(q);
    },
    [searchQuery]
  );

  const handleSearchChange = useCallback(
    (_e: React.ChangeEvent<HTMLInputElement>, data: { value: string }) => {
      setSearchQuery(data.value);
    },
    []
  );

  return (
    <div className={styles.container}>
      {/* Tab Bar */}
      <div className={styles.tabBar}>
        <button
          className={activeTab === "inbuilt" ? styles.tabActive : styles.tab}
          onClick={() => {
            setActiveTab("inbuilt");
            setConflictInfo(null);
            searchRef.current?.focus();
          }}
        >
          Inbuilt
        </button>
        <button
          className={activeTab === "custom" ? styles.tabActive : styles.tab}
          onClick={() => {
            setActiveTab("custom");
            setEditingId(null);
            setConflictInfo(null);
            searchRef.current?.focus();
          }}
        >
          Custom
        </button>
      </div>

      {/* Search Bar */}
      <Input
        ref={searchRef}
        className={styles.searchBar}
        size="small"
        placeholder="Search shortcuts…"
        contentBefore={<SearchRegular />}
        contentAfter={
          searchQuery ? (
            <button
              onClick={() => setSearchQuery("")}
              style={{
                border: "none",
                background: "none",
                cursor: "pointer",
                display: "flex",
                alignItems: "center",
                padding: 0,
                color: "inherit",
                fontSize: "14px",
                lineHeight: 1,
              }}
              aria-label="Clear search"
            >
              <DismissRegular />
            </button>
          ) : undefined
        }
        value={searchQuery}
        onChange={handleSearchChange}
      />

      {activeTab === "inbuilt" ? (
        /* ── Inbuilt Tab: Categorized shortcut groups ── */
        <div className={styles.listContainer}>
          {INBUILT_SHORTCUTS.map((group, gi) => ({
            group,
            gi,
            filteredItems: group.items
              .map((item, ii) => ({ item, ii }))
              .filter(({ item, ii }) =>
                matchesSearch(item.name, INBUILT_LOOKUP.keys[`i-${gi}-${ii}`])
              ),
          })).filter(({ filteredItems }) => filteredItems.length > 0)
          .map(({ group, gi, filteredItems }) => (
            <React.Fragment key={gi}>
              <div className={styles.categoryHeader}>{group.category}</div>
              {filteredItems.map(({ item, ii }) => {
                const id = `i-${gi}-${ii}`;
                return (
                  <ShortcutRow
                    key={id}
                    action={{ id, name: item.name }}
                    shortcutKey={INBUILT_LOOKUP.keys[id]}
                  />
                );
              })}
            </React.Fragment>
          ))}
        </div>
      ) : (
        /* ── Custom Tab: Categorized shortcut groups ── */
        <>
          {confirmReset ? (
            <div className={styles.confirmBar}>
              <span className={styles.confirmText}>
                Reset all {Object.keys(customOverrides).length} custom shortcuts to defaults?
              </span>
              <button className={`${styles.confirmBtn} ${styles.confirmBtnYes}`} onClick={handleResetAllConfirm}>
                Reset All
              </button>
              <button className={`${styles.confirmBtn} ${styles.confirmBtnNo}`} onClick={handleResetAllCancel}>
                Cancel
              </button>
            </div>
          ) : Object.keys(customOverrides).length > 0 && (
            <div className={styles.toolbar}>
              <button className={styles.resetAllBtn} onClick={handleResetAllClick}>
                <ArrowUndoRegular />
                Reset All
              </button>
            </div>
          )}
          <div className={styles.listContainer}>
            {CUSTOM_SHORTCUTS.map((group, gi) => ({
              group,
              gi,
              filteredItems: group.items
                .map((item, ii) => ({ item, ii }))
                .filter(({ item, ii }) =>
                  matchesSearch(item.name, getShortcutKey(`c-${gi}-${ii}`, item.key))
                ),
            })).filter(({ filteredItems }) => filteredItems.length > 0)
            .map(({ group, gi, filteredItems }) => {
              return (
                <React.Fragment key={gi}>
                  <div className={styles.categoryHeader}>{group.category}</div>
                  {filteredItems.map(({ item, ii }) => {
                    const id = `c-${gi}-${ii}`;
                    const isOverridden = id in customOverrides;
                    return (
                      <ShortcutRow
                        key={id}
                        action={{ id, name: item.name }}
                        shortcutKey={getShortcutKey(id, item.key)}
                        onEdit={() => handleEdit(id)}
                        isEditing={editingId === id}
                        onSave={(newKey) => handleSave(id, newKey)}
                        onCancel={handleCancel}
                        conflicts={editingId === id && conflictInfo ? conflictInfo.conflicts : undefined}
                        onSaveConfirm={(newKey) => handleSaveConfirm(id, newKey)}
                        onReset={isOverridden ? () => handleReset(id) : undefined}
                        validationError={editingId === id && validationError ? validationError : undefined}
                      />
                    );
                  })}
                </React.Fragment>
              );
            })}
          </div>
        </>
      )}
    </div>
  );
};

export default ShortcutManager;
