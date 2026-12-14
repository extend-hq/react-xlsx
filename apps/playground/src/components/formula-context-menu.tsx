import * as React from "react";
import { Sparkles } from "lucide-react";
import type { XlsxContextMenuAction, XlsxContextMenuRenderProps } from "@extend-ai/react-xlsx";
import { ContextMenu, ContextMenuTrigger, ContextMenuCheckboxItem, ContextMenuItem, ContextMenuPopup, ContextMenuSeparator, ContextMenuShortcut, ContextMenuSub, ContextMenuSubTrigger } from "@/components/ui/context-menu";

export function FormulaContextMenu({ menu }: { menu: XlsxContextMenuRenderProps }) {
  const [host, setHost] = React.useState<HTMLDivElement | null>(null);
  const renderActions = (actions: XlsxContextMenuAction[]): React.ReactNode => actions.map(action => (
    <React.Fragment key={action.id}>
      {action.separatorBefore && <ContextMenuSeparator />}
      {action.children ? <ContextMenuSub>
        <ContextMenuSubTrigger disabled={action.disabled || menu.busy}>{action.label}</ContextMenuSubTrigger>
        <ContextMenuPopup portalProps={{ container: host }} positionMethod="fixed" side="inline-end" align="start" sideOffset={2} className="min-w-56">
          {renderActions(action.children)}
        </ContextMenuPopup>
      </ContextMenuSub> : typeof action.checked === "boolean" ? <ContextMenuCheckboxItem checked={action.checked} indicatorPlacement="end" disabled={action.disabled || menu.busy} closeOnClick={false} onCheckedChange={() => void menu.runAction(action.id)}>
        {action.label}
      </ContextMenuCheckboxItem> : <ContextMenuItem disabled={action.disabled || menu.busy} variant={action.destructive ? "destructive" : "default"} closeOnClick={false} onClick={() => void menu.runAction(action.id)}>
        {action.id.startsWith("custom:") && <Sparkles className="size-4" />}{action.label}
        {action.shortcut && <ContextMenuShortcut>{action.shortcut}</ContextMenuShortcut>}
      </ContextMenuItem>}
    </React.Fragment>
  ));
  return (
    <div ref={setHost} className={menu.isDark ? "dark" : undefined} style={{ width: 1, height: 1 }} onKeyDown={event => event.stopPropagation()}>
      <ContextMenu open={host !== null} onOpenChange={open => { if (!open) menu.closeMenu(); }}>
        <ContextMenuTrigger className="block size-px" />
        <ContextMenuPopup anchor={host} positionMethod="fixed" portalProps={{ container: host }} side="bottom" sideOffset={0} align="start" finalFocus={false} className="w-56">
          {renderActions(menu.actions)}
          {menu.error && <p role="alert" className="px-2 py-1 text-xs text-destructive">{menu.error}</p>}
        </ContextMenuPopup>
      </ContextMenu>
    </div>
  );
}
