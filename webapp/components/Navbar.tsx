"use client";

import Link from "next/link";
import { usePathname } from "next/navigation";
import { Brain, BookOpen, Calendar, LayoutDashboard } from "lucide-react";
import { ThemeToggle } from "./ThemeToggle";
import { cn } from "@/lib/utils";

const links = [
  { href: "/", label: "Dashboard", icon: LayoutDashboard },
  { href: "/today", label: "Today", icon: Calendar },
  { href: "/browse", label: "Browse", icon: BookOpen },
];

export function Navbar() {
  const pathname = usePathname();
  return (
    <header className="sticky top-0 z-30 w-full border-b border-(--border) bg-(--background)/80 backdrop-blur supports-[backdrop-filter]:bg-(--background)/70">
      <div className="mx-auto max-w-6xl px-4 h-14 flex items-center gap-3">
        <Link
          href="/"
          className="flex items-center gap-2 font-semibold text-base tracking-tight"
        >
          <span className="inline-flex w-8 h-8 items-center justify-center rounded-lg bg-(--primary) text-(--primary-foreground)">
            <Brain className="w-4 h-4" />
          </span>
          <span className="hidden sm:inline">Interview Prep</span>
        </Link>

        <nav className="ml-2 flex items-center gap-1">
          {links.map(({ href, label, icon: Icon }) => {
            const active =
              href === "/" ? pathname === "/" : pathname.startsWith(href);
            return (
              <Link
                key={href}
                href={href}
                className={cn(
                  "px-3 h-9 inline-flex items-center gap-1.5 rounded-lg text-sm transition",
                  active
                    ? "bg-(--accent) text-(--accent-foreground) font-medium"
                    : "text-(--muted-foreground) hover:bg-(--accent) hover:text-(--accent-foreground)",
                )}
              >
                <Icon className="w-4 h-4" />
                <span className="hidden sm:inline">{label}</span>
              </Link>
            );
          })}
        </nav>

        <div className="flex-1" />
        <ThemeToggle />
      </div>
    </header>
  );
}
