import { NextResponse } from "next/server";
import { getRuntimeModeInfo } from "@/lib/runtime-mode";

export const dynamic = "force-dynamic";

export async function GET() {
  return NextResponse.json(getRuntimeModeInfo(), {
    headers: { "Cache-Control": "no-store" },
  });
}
