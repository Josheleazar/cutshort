import * as React from "react";
import { useEffect, useState, useCallback, useRef } from "react";
import { Button, makeStyles, tokens } from "@fluentui/react-components";
import { EditRegular, ArrowUndoRegular } from "@fluentui/react-icons";

export interface ActionDef {
  id: string;
  name: string;
}

export interface ConflictEntry {
  name: string;
  source: "Inbuilt" | "Custom";
}

export interface ShortcutRowProps {
  action: ActionDef;
  shortcutKey: string;
  onEdit?: () => void;
  isEditing?: boolean;
  onSave?: (newKey: string) => void;
  onCancel?: () => void;
  conflicts?: ConflictEntry[];
  onSaveConfirm?: (newKey: string) => void;
  onReset?: () => void;
}

const MODIFIER_KEYS = new Set([
  "ControlLeft", "ControlRight", "ShiftLeft", "ShiftRight",
  "AltLeft", "AltRight", "MetaLeft", "MetaRight",
  "CapsLock", "Tab", "Escape", "Fn", "FnLock",
]);

/**
 * Convert a W3C UI Events code value (physical key identity) to an
 * Office-compatible key name.  Using e.code instead of e.key ensures
 * symbol keys ({, }, |, :, ?, etc.) map to their base physical key
 * (BracketLeft, BracketRight, Backslash, Semicolon, Slash) regardless
 * of Shift state or keyboard layout.
 */
function normalizeCode(code: string): string {
  // Strip "Key" prefix: KeyA → A, KeyZ → Z
  if (code.startsWith("Key") && code.length === 4) {
    return code[3];
  }
  // Strip "Digit" prefix: Digit0 → 0, Digit9 → 9
  if (code.startsWith("Digit") && code.length === 6) {
    return code[5];
  }
  // All other code values (BracketLeft, Slash, Semicolon, ArrowUp,
  // PageUp, Enter, Space, F1-F12, etc.) pass through as-is.
  return code;
}

/**
 * Map a normalized key name to a compact display version for the badge.
 * Only affects what the user sees — the value sent to Office registration
 * is unchanged (see normalizeCode).
 */
const DISPLAY_MAP: Record<string, string> = {
  ArrowUp: "↑",
  ArrowDown: "↓",
  ArrowLeft: "←",
  ArrowRight: "→",
  Delete: "Del",
  Insert: "Ins",
  PageUp: "PgUp",
  PageDown: "PgDn",
};

function toDisplayKey(key: string): string {
  return DISPLAY_MAP[key] ?? key;
}

const useStyles = makeStyles({
  row: {
    display: "flex",
    alignItems: "center",
    padding: "5px 14px",
    minHeight: "32px",
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    transition: "background-color 0.1s ease",
    ":hover": {
      backgroundColor: tokens.colorNeutralBackground1Hover,
    },
  },
  rowEditing: {
    backgroundColor: tokens.colorBrandBackground2,
  },
  name: {
    flex: 1,
    minWidth: 0,
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
    lineHeight: tokens.lineHeightBase200,
  },
  badge: {
    flexShrink: 0,
    padding: "1px 7px",
    marginLeft: "8px",
    borderRadius: tokens.borderRadiusSmall,
    backgroundColor: tokens.colorNeutralBackground5,
    color: tokens.colorNeutralForeground2,
    fontSize: tokens.fontSizeBase100,
    fontFamily: "SF Mono, Monaco, Consolas, monospace",
    letterSpacing: "0.2px",
    whiteSpace: "nowrap",
    lineHeight: tokens.lineHeightBase200,
  },
  captureBadge: {
    flexShrink: 0,
    padding: "1px 7px",
    marginLeft: "8px",
    borderRadius: tokens.borderRadiusSmall,
    backgroundColor: tokens.colorBrandBackground2,
    color: tokens.colorBrandForeground1,
    fontSize: tokens.fontSizeBase100,
    fontFamily: "SF Mono, Monaco, Consolas, monospace",
    letterSpacing: "0.2px",
    whiteSpace: "nowrap",
    lineHeight: tokens.lineHeightBase200,
    border: `1px dashed ${tokens.colorBrandForeground1}`,
    minWidth: "80px",
    textAlign: "center",
  },
  captureBadgeConflict: {
    flexShrink: 0,
    padding: "1px 7px",
    marginLeft: "8px",
    borderRadius: tokens.borderRadiusSmall,
    backgroundColor: tokens.colorStatusWarningBackground3,
    color: tokens.colorStatusWarningForeground3,
    fontSize: tokens.fontSizeBase100,
    fontFamily: "SF Mono, Monaco, Consolas, monospace",
    letterSpacing: "0.2px",
    whiteSpace: "nowrap",
    lineHeight: tokens.lineHeightBase200,
    border: `1px solid ${tokens.colorStatusWarningForeground3}`,
    minWidth: "80px",
    textAlign: "center",
  },
  conflictRow: {
    display: "flex",
    alignItems: "center",
    gap: "6px",
    marginLeft: "8px",
  },
  conflictText: {
    fontSize: tokens.fontSizeBase100,
    color: tokens.colorStatusWarningForeground3,
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
    maxWidth: "200px",
  },
  conflictBtn: {
    border: "none",
    background: "none",
    padding: "2px 6px",
    fontSize: tokens.fontSizeBase100,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorStatusWarningForeground3,
    cursor: "pointer",
    borderRadius: tokens.borderRadiusSmall,
    ":hover": {
      backgroundColor: tokens.colorNeutralBackground3,
    },
  },
  editBtn: {
    minWidth: "24px",
    minHeight: "24px",
    padding: "2px",
    marginLeft: "4px",
  },
});

const ShortcutRow: React.FC<ShortcutRowProps> = (props: ShortcutRowProps) => {
  const { action, shortcutKey, onEdit, isEditing, onSave, onCancel, conflicts, onSaveConfirm, onReset } = props;
  const styles = useStyles();
  const [capturedText, setCapturedText] = useState("");
  const rawComboRef = useRef<string>("");
  const captureRef = useRef<HTMLSpanElement>(null);

  const handleKeyDown = useCallback(
    (e: KeyboardEvent) => {
      if (!isEditing) return;
      // Don't intercept keystrokes when focus is in another input (e.g. search bar)
      if (e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement || e.target instanceof HTMLSelectElement) return;
      e.preventDefault();
      e.stopPropagation();

      if (e.code === "Escape") {
        onCancel?.();
        return;
      }
      if (e.code === "Tab" || e.code === "Enter") return;

      const mods: string[] = [];
      if (e.ctrlKey) mods.push("Ctrl");
      if (e.shiftKey) mods.push("Shift");
      if (e.altKey) mods.push("Alt");
      if (e.metaKey) mods.push("Win");

      const mainKey = normalizeCode(e.code);

      if (MODIFIER_KEYS.has(e.code)) {
        setCapturedText(mods.length ? mods.join("+") + "+…" : "…");
        return;
      }

      if (mods.length === 0) return;

      const combo = [...mods, mainKey].join("+");
      const displayCombo = [...mods, toDisplayKey(mainKey)].join("+");
      rawComboRef.current = combo;
      setCapturedText(displayCombo);
      onSave?.(combo);
    },
    [isEditing, onSave]
  );

  useEffect(() => {
    if (!isEditing) {
      setCapturedText("");
      return undefined;
    }
    setCapturedText("…");
    captureRef.current?.focus();
    window.addEventListener("keydown", handleKeyDown, true);
    return () => window.removeEventListener("keydown", handleKeyDown, true);
  }, [isEditing, handleKeyDown]);

  return (
    <div className={`${styles.row} ${isEditing ? styles.rowEditing : ""}`}>
      <div className={styles.name}>{action.name}</div>
      <div className={styles.conflictRow}>
        {isEditing ? (
          <span
            ref={captureRef}
            className={
              conflicts?.length
                ? styles.captureBadgeConflict
                : styles.captureBadge
            }
            tabIndex={0}
            onFocus={() => setCapturedText("…")}
          >
            {capturedText || "…"}
          </span>
        ) : (
          <span className={styles.badge}>{shortcutKey}</span>
        )}
        {conflicts && conflicts.length > 0 && isEditing && (
          <>
            <span className={styles.conflictText}>
              Conflicts with {conflicts.map(c => c.name + " (" + c.source + ")").join(", ")}
            </span>
            <button className={styles.conflictBtn} onClick={() => onSaveConfirm?.(rawComboRef.current)}>
              Save
            </button>
            <button className={styles.conflictBtn} onClick={onCancel}>
              Discard
            </button>
          </>
        )}
      </div>
      {onEdit && !isEditing && (
        <Button
          className={styles.editBtn}
          size="small"
          appearance="subtle"
          icon={<EditRegular />}
          onClick={onEdit}
        />
      )}
      {onReset && !isEditing && (
        <Button
          className={styles.editBtn}
          size="small"
          appearance="subtle"
          icon={<ArrowUndoRegular />}
          onClick={onReset}
          title="Reset to default"
        />
      )}
    </div>
  );
};

export default ShortcutRow;
