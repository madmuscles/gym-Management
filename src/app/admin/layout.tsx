import type { ReactNode } from "react";

import { Sidebar } from "@/components/layout/Sidebar";
import { MobileSidebar } from "@/components/layout/MobileSidebar";
import { requireAdmin } from "@/lib/admin-auth";

export default async function AdminLayout({ children }: { children: ReactNode }) {
  await requireAdmin();

  return (
    <div className="relative isolate min-h-screen bg-[#FFEADE] [font-family:var(--font-raleway),sans-serif]">
      <div
        aria-hidden="true"
        className="pointer-events-none fixed inset-0 z-20 grid place-items-center overflow-hidden"
      >
        <div className="size-[min(55vw,24rem)] bg-[url('/logo.png')] bg-contain bg-center bg-no-repeat opacity-[0.06]" />
      </div>
      <div className="relative z-10">
        <MobileSidebar />
        <div className="lg:grid lg:grid-cols-[240px_minmax(0,1fr)]">
          <div className="sticky top-0 hidden h-screen lg:block">
            <Sidebar />
          </div>
          <div className="min-w-0">
            <main className="p-4 pt-20 sm:p-6 sm:pt-20 lg:p-8">{children}</main>
          </div>
        </div>
      </div>
    </div>
  );
}
