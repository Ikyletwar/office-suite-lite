import { useEffect, useState } from "preact/hooks";
import { RIBBON, type Control, type GridControl } from "./ribbonConfig";
import type { AppKind, RibbonMeta } from "../../core/bridge";

interface Props {
  app: AppKind;
  meta: RibbonMeta;
  onCommand: (id: string, arg?: unknown) => void;
  onFileMenu: () => void;
}

function cx(...parts: Array<string | false | undefined>): string {
  return parts.filter(Boolean).join(" ");
}

function GridPicker({ control, onCommand }: { control: GridControl; onCommand: (id: string, arg?: unknown) => void }) {
  const [hover, setHover] = useState({ r: 0, c: 0 });
  const cells: number[] = [];
  for (let r = 1; r <= 8; r += 1) for (let c = 1; c <= 8; c += 1) cells.push(r * 10 + c);
  return (
    <div class="rb-gridwrap">
      <button class="rb-btn rb-large" type="button">
        <span class="rb-icon">▦</span>
        <span class="rb-text">{control.label}</span>
      </button>
      <div class="rb-gridpop">
        <div class="rb-grid" onMouseLeave={() => setHover({ r: 0, c: 0 })}>
          {cells.map((key) => {
            const r = Math.floor(key / 10);
            const c = key % 10;
            const on = r <= hover.r && c <= hover.c;
            return (
              <div
                key={key}
                class={cx("rb-gridcell", on && "on")}
                onMouseEnter={() => setHover({ r, c })}
                onClick={() => onCommand(control.id, `${r}x${c}`)}
              />
            );
          })}
        </div>
        <div class="rb-gridlabel">
          {hover.r > 0 ? `${hover.r} × ${hover.c} table` : "Pilih ukuran tabel"}
        </div>
      </div>
    </div>
  );
}

function ControlView({
  control,
  meta,
  onCommand
}: {
  control: Control;
  meta: RibbonMeta;
  onCommand: (id: string, arg?: unknown) => void;
}) {
  if (control.kind === "grid") return <GridPicker control={control} onCommand={onCommand} />;

  if (control.kind === "toggle") {
    const active = Boolean(meta[control.state]);
    return (
      <button
        type="button"
        class={cx("rb-btn", active && "active")}
        title={control.label}
        onClick={() => onCommand(control.id)}
      >
        <span class={cx("rb-icon", control.icon === "I" && "italic", control.icon === "U" && "underline")}>{control.icon}</span>
        <span class="rb-text">{control.label}</span>
      </button>
    );
  }

  if (control.kind === "color") {
    const value = String(meta[control.state] ?? "#000000");
    return (
      <label class="rb-color" title={control.label}>
        <span class="rb-icon">{control.icon}</span>
        <span class="rb-swatch" style={{ background: value }} />
        <input
          type="color"
          value={/^#[0-9a-f]{6}$/i.test(value) ? value : "#000000"}
          onInput={(e) => onCommand(control.id, (e.target as HTMLInputElement).value)}
        />
      </label>
    );
  }

  if (control.kind === "select") {
    const current = String(meta[control.state] ?? control.options[0]?.value ?? "");
    return (
      <label class="rb-select">
        <span class="rb-select-label">{control.label}</span>
        <select
          style={{ width: `${control.width ?? 110}px` }}
          value={current}
          onChange={(e) => onCommand(control.id, (e.target as HTMLSelectElement).value)}
        >
          {control.options.map((o) => (
            <option key={o.value} value={o.value}>
              {o.label}
            </option>
          ))}
        </select>
      </label>
    );
  }

  return (
    <button
      type="button"
      class={cx("rb-btn", control.size === "large" && "rb-large", control.accent && "accent")}
      title={control.label}
      onClick={() => onCommand(control.id)}
    >
      <span class="rb-icon">{control.icon}</span>
      <span class="rb-text">{control.label}</span>
    </button>
  );
}

export function OfficeRibbon({ app, meta, onCommand, onFileMenu }: Props) {
  const tabs = RIBBON[app];
  const [tab, setTab] = useState<string>("home");
  const [collapsed, setCollapsed] = useState(false);

  useEffect(() => {
    if (!tabs.some((t) => t.id === tab)) setTab("home");
  }, [app, tab, tabs]);

  const active = tabs.find((t) => t.id === tab) ?? tabs[0];

  return (
    <div class="ribbon">
      <div class="ribbon-tabs">
        <button type="button" class="ribbon-file" onClick={onFileMenu}>
          File
        </button>
        {tabs.map((t) => (
          <button
            key={t.id}
            type="button"
            class={cx("ribbon-tab", t.id === active.id && "active", collapsed && "collapsed")}
            onClick={() => {
              setTab(t.id);
              setCollapsed(false);
            }}
          >
            {t.label}
          </button>
        ))}
        <span class="ribbon-spacer" />
        <button
          type="button"
          class="ribbon-collapse"
          title={collapsed ? "Expand Ribbon" : "Collapse Ribbon"}
          onClick={() => setCollapsed((v) => !v)}
        >
          {collapsed ? "▴" : "▾"}
        </button>
      </div>
      {!collapsed && (
        <div class="ribbon-body">
          {active.groups.map((group) => (
            <div class="ribbon-group" key={group.label}>
              <div class="ribbon-group-items">
                {group.controls.map((control) => (
                  <ControlView key={`${control.id}:${control.kind}`} control={control} meta={meta} onCommand={onCommand} />
                ))}
              </div>
              <div class="ribbon-group-label">{group.label}</div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
