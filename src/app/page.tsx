"use client";
import { useState, useEffect } from "react";
import { useRouter } from "next/navigation";
import { createClient } from "@supabase/supabase-js";

const supabase = createClient(
  process.env.NEXT_PUBLIC_SUPABASE_URL!,
  process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY!
);

type StaffOption = { id: string; name: string; role: string };

// Login list comes from the Supabase `staff` table (only active people), so
// adding or deactivating someone in Manage Staff needs no code change.
// This order keeps the familiar names at the top; anyone new goes at the end.
const PREFERRED_ORDER = ["nishant", "arun", "gowtham", "vishnu", "ahila", "stephen", "niranjana", "rafiq"];

export default function LoginPage() {
  const [selectedUser, setSelectedUser] = useState("nishant");
  const [pin, setPin] = useState("");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  const [checkingSession, setCheckingSession] = useState(true);
  const [staffList, setStaffList] = useState<StaffOption[]>([]);
  const [listError, setListError] = useState("");
  const router = useRouter();

  // This is the fix for "asks for login every single time" — opening the app
  // (or reopening the installed icon) used to always show this form first,
  // even when a valid session was still sitting in localStorage from before.
  // Now: if we're already logged in, skip straight to the dashboard instead
  // of making them re-enter their PIN. Also remembers the last person who
  // used this device, so even a fresh login starts on their name instead of
  // defaulting back to Nishant every time.
  useEffect(() => {
    const stored = localStorage.getItem("currentUser");
    if (stored) {
      try {
        const parsed = JSON.parse(stored);
        if (parsed && typeof parsed === "object" && parsed.id) {
          router.replace("/dashboard");
          return;
        }
      } catch {
        localStorage.removeItem("currentUser");
      }
    }
    setCheckingSession(false);
  }, [router]);

  // Load everyone who is allowed to log in.
  useEffect(() => {
    (async () => {
      const { data, error: listErr } = await supabase
        .from("staff")
        .select("id, name, role")
        .eq("active", true);
      if (listErr || !data) { setListError("Couldn't load the staff list. Please refresh."); return; }
      const rank = (id: string) => { const i = PREFERRED_ORDER.indexOf(id); return i === -1 ? 999 : i; };
      const sorted = [...data].sort((a, b) => rank(a.id) - rank(b.id) || a.name.localeCompare(b.name));
      setStaffList(sorted);
      const lastUser = localStorage.getItem("tf_last_user");
      if (lastUser && sorted.some((s) => s.id === lastUser)) setSelectedUser(lastUser);
      else if (sorted.length && !sorted.some((s) => s.id === "nishant")) setSelectedUser(sorted[0].id);
    })();
  }, []);

  const handleLogin = async () => {
    setError("");
    setLoading(true);
    const { data, error: dbError } = await supabase
      .from("staff")
      .select("*")
      .eq("id", selectedUser)
      .eq("pin", pin)
      .eq("active", true)
      .maybeSingle();
    setLoading(false);
    if (dbError) { setError("Login is temporarily unavailable. Please try again in a moment."); return; }
    if (!data) { setError("Wrong PIN. Try again."); return; }
    localStorage.setItem("currentUser", JSON.stringify(data));
    localStorage.setItem("tf_last_user", selectedUser);

try {
  const res = await fetch("/api/activity/login", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ staff_id: selectedUser }),
  });
  const { session_id } = await res.json();
  if (session_id) localStorage.setItem("tf_session_id", session_id);
} catch {
  // don't block login if this fails
}

router.push("/dashboard");
  };

  if (checkingSession) {
    return <div className="min-h-screen bg-black" />;
  }

  return (
    <div className="min-h-screen bg-black flex items-center justify-center relative overflow-hidden">
      <div className="absolute inset-0" style={{ backgroundImage: "linear-gradient(rgba(255,255,255,0.03) 1px, transparent 1px), linear-gradient(90deg, rgba(255,255,255,0.03) 1px, transparent 1px)", backgroundSize: "50px 50px" }} />
      <div className="relative z-10 w-[420px] bg-zinc-950 border border-zinc-800 p-12">
        <div className="border-b border-zinc-800 pb-6 mb-8">
          <h1 className="text-4xl font-black tracking-tight text-white">TASK<span className="text-yellow-400">FORCE IQ</span></h1>
          <p className="mt-1 text-[11px] font-mono text-zinc-500 uppercase tracking-widest">Brownie Heaven // Staff Accountability System</p>
        </div>
        <div className="space-y-5">
          <div>
            <label className="block text-[11px] font-mono text-zinc-500 uppercase tracking-widest mb-2">Select User</label>
            <select value={selectedUser} onChange={(e) => setSelectedUser(e.target.value)} className="w-full bg-black border border-zinc-800 text-white px-4 py-3.5 focus:outline-none focus:border-yellow-400 transition-colors font-mono text-sm">
              {staffList.map((s) => <option key={s.id} value={s.id}>{s.name} — {s.role}</option>)}
            </select>
          </div>
          <div>
            <label className="block text-[11px] font-mono text-zinc-500 uppercase tracking-widest mb-2">PIN</label>
            <input type="password" value={pin} onChange={(e) => setPin(e.target.value)} onKeyDown={(e) => e.key === "Enter" && handleLogin()} placeholder="Enter your PIN" className="w-full bg-black border border-zinc-800 text-white px-4 py-3.5 focus:outline-none focus:border-yellow-400 transition-colors" />
          </div>
          {listError && <p className="text-red-500 font-mono text-xs uppercase">{listError}</p>}
          {error && <p className="text-red-500 font-mono text-xs uppercase">{error}</p>}
          <button onClick={handleLogin} disabled={loading} className="w-full bg-yellow-400 text-black font-bold tracking-widest text-sm py-4 hover:opacity-90 transition-opacity uppercase mt-2 disabled:opacity-50">
            {loading ? "Checking..." : "Enter System →"}
          </button>
        </div>
        <div className="mt-6 p-3 bg-yellow-400/5 border-l-2 border-yellow-400 text-xs text-zinc-400 leading-relaxed">
          <strong className="text-white">BROWNIE HEAVEN.</strong> Internal use only. All actions are logged.
        </div>
      </div>
    </div>
  );
}
