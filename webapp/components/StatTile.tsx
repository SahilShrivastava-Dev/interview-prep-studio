import type { ReactNode } from "react";

export function StatTile({
  label,
  value,
  hint,
  icon,
}: {
  label: string;
  value: string | number;
  hint?: string;
  icon?: ReactNode;
}) {
  return (
    <div className="rounded-xl border border-(--border) bg-(--card) p-4 flex flex-col gap-1.5">
      <div className="flex items-center justify-between text-(--muted-foreground)">
        <span className="text-xs uppercase tracking-wide font-medium">
          {label}
        </span>
        {icon && <span className="opacity-70">{icon}</span>}
      </div>
      <div className="text-2xl font-semibold tabular-nums">{value}</div>
      {hint && (
        <div className="text-xs text-(--muted-foreground)">{hint}</div>
      )}
    </div>
  );
}
