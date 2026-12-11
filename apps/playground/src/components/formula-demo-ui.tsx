import * as React from "react";
import { Popover, PopoverPopup } from "@/components/ui/popover";
import "./formula-editor-demo.css";

export const formulaActionClassName = "h-auto min-h-8 w-full cursor-default justify-start gap-2 rounded-sm border-0 px-2 py-1 text-base font-normal sm:h-auto sm:min-h-7 sm:text-sm";

export function FormulaDemoPopover({ open, isDark, onEscape, label, children }: {
  open: boolean;
  isDark: boolean;
  onEscape: () => void;
  label: string;
  children: React.ReactNode;
}) {
  const [host, setHost] = React.useState<HTMLDivElement | null>(null);
  return (
    <div ref={setHost} className={`playground-formula-overlay${isDark ? " dark" : ""}`} style={{ position: "absolute", inset: 0 }}>
      <Popover open={open && host !== null} modal={false} onOpenChange={(next, details) => {
        if (!next && details.reason === "escape-key") onEscape();
        else details.cancel();
      }}>
        <PopoverPopup
          anchor={host}
          positionMethod="fixed"
          portalProps={{ container: host }}
          align="start"
          side="bottom"
          sideOffset={8}
          initialFocus={false}
          finalFocus={false}
          aria-label={label}
          className="playground-editor-actions pointer-events-auto w-64 max-w-[calc(100vw-16px)] transition-[scale,opacity] duration-150 ease-out data-ending-style:scale-98 data-ending-style:opacity-0 motion-reduce:transition-none [&_[data-slot=popover-viewport]]:p-1"
        >{children}</PopoverPopup>
      </Popover>
    </div>
  );
}
