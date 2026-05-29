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
  /** Error message shown inline while editing stays open so the user can retry */
  validationError?: string;
}

const MODIFIER_KEYS = new Set(["Control", "Shift", "Alt", "Meta", "CapsLock", "Tab", "Escape", "Fn", "FnLock"]);

function normalizeKey(key: string): string {
  const map: Record<string, string> = {
    " ": "Space",
    ArrowUp: "\u2191",
    ArrowDown: "\u2193",
    ArrowLeft: "\u2190",
    ArrowRight: "\u2192",
    Enter: "Enter",
    Backspace: "Backspace",
    Delete: "Del",
    Insert: "Ins",
    PageUp: "PgUp",
    PageDown: "PgDn",
    Home: "Home",
    End: "End",
  };
  return map[key] ?? (key.length === 1 ? key.toUpperCase() : key);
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
  captureBadgeError: {
    flexShrink: 0,
    padding: "1px 7px",
    marginLeft: "8px",
    borderRadius: tokens.borderRadiusSmall,
    backgroundColor: tokens.colorStatusDangerBackground3,
    color: tokens.colorStatusDangerForeground3,
    fontSize: tokens.fontSizeBase100,
    fontFamily: "SF Mono, Monaco, Consolas, monospace",
    letterSpacing: "0.2px",
    whiteSpace: "nowrap",
    lineHeight: tokens.lineHeightBase200,
    border: `1px solid ${tokens.colorStatusDangerForeground3}`,
    minWidth: "80px",
    textAlign: "center",
  },
  validationErrorRow: {
    display: "flex",
    alignItems: "center",
    gap: "6px",
    marginLeft: "8px",
  },
  validationErrorText: {
    fontSize: tokens.fontSizeBase100,
    color: tokens.colorStatusDangerForeground3,
    whiteSpace: "nowrap",
  },
  editBtn: {
    minWidth: "24px",
    minHeight: "24px",
    padding: "2px",
    marginLeft: "4px",
  },
});

const ShortcutRow: React.FC<ShortcutRowProps> = (props: ShortcutRowProps) => {
  const { action, shortcutKey, onEdit, isEditing, onSave, onCancel, conflicts, onSaveConfirm, onReset, validationError } = props;
  const styles = useStyles();
  const [capturedText, setCapturedText] = useState("");
  const captureRef = useRef<HTMLSpanElement>(null);

  const handleKeyDown = useCallback(
    (e: KeyboardEvent) => {
      if (!isEditing) return;
      // Don't intercept keystrokes when focus is in another input (e.g. search bar)
      if (e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement || e.target instanceof HTMLSelectElement) return;
      e.preventDefault();
      e.stopPropagation();

      if (e.key === "Escape") {
        onCancel?.();
        return;
      }
      if (e.key === "Tab" || e.key === "Enter") return;

      const mods: string[] = [];
      if (e.ctrlKey) mods.push("Ctrl");
      if (e.shiftKey) mods.push("Shift");
      if (e.altKey) mods.push("Alt");
      if (e.metaKey) mods.push("Win");

      const mainKey = normalizeKey(e.key);

      if (MODIFIER_KEYS.has(e.key)) {
        setCapturedText(mods.length ? mods.join("+") + "+…" : "…");
        return;
      }

      if (mods.length === 0) return;

      const combo = [...mods, mainKey].join("+");
      setCapturedText(combo);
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
              validationError
                ? styles.captureBadgeError
                : conflicts?.length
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
        {validationError && isEditing && (
          <span className={styles.validationErrorRow}>
            <span className={styles.validationErrorText}>{validationError}</span>
          </span>
        )}
        {conflicts && conflicts.length > 0 && isEditing && (
          <>
            <span className={styles.conflictText}>
              Conflicts with {conflicts.map(c => c.name + " (" + c.source + ")").join(", ")}
            </span>
            <button className={styles.conflictBtn} onClick={() => onSaveConfirm?.(capturedText)}>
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
