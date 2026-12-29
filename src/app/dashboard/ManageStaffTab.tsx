"use client";
import { useEffect, useState } from "react";
import { supabase } from "@/lib/supabase";

// Manage Staff — Owner / Founder's Office only.
// Add a login, replace someone who left (new person takes over the same role),
// or switch a login off/on. Nothing is ever deleted: a switched-off person's old
// reports, tasks and attendance keep their name. PINs are never shown here.

type Row = { id: string; name: string; role: string; active: boolean };

// These people can't be switched off from here (so nobody locks themselves out).
const PROTECTED = ["nishant", "niranjana"];
// Roles whose outlets are still set in code — replacing them needs a quick code change.
const OUTLET_ROLES = ["Asst. Ops Manager", "Custom Cakes & Asst Ops", "Outlet Manager"];

const inputCls = "bg-black border border-zinc-800 text-white px-3 py-2.5 focus:outline-none focus:border-yellow-400 transition-colors text-sm";
const btnCls = "px-3 py-2 text-[11px] font-mono uppercase tracking-widest border transition-colors disabled:opacity-40";

const slug = (name: string) => name.trim().toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_+|_+$/g, "") || "staff";

export default function ManageStaffTab() {
  const [rows, setRows] = useState<Row[]>([]);
  const [loading, setLoading] = useState(true);
  const [busy, setBusy] = useState(false);
  const [showFormer, setShowFormer] = useState(false);
  const [msg, setMsg] = useState<{ ok: boolean; text: string } | null>(null);

  // Add form
  const [newName, setNewName] = useState("");
  const [newRole, setNewRole] = useState("");
  const [customRole, setCustomRole] = useState("");
  const [newPin, setNewPin] = useState("");

  // Replace form (one open at a time)
  const [replacingId, setReplacingId] = useState<string | null>(null);
  const [repName, setRepName] = useState("");
  const [repPin, setRepPin] = useState("");

  const load = async () => {
    setLoading(true);
    const { data, error } = await supabase.from("staff").select("id, name, role, active");
    if (error) setMsg({ ok: false, text: "Couldn't load staff: " + error.message });
    setRows(((data || []) as Row[]).sort((a, b) => Number(b.active) - Number(a.active) || a.name.localeCompare(b.name)));
    setLoading(false);
  };
  useEffect(() => { load(); }, []);

  const roles = Array.from(new Set(rows.map((r) => r.role))).sort();
  const uniqueId = (name: string) => {
    const base = slug(name);
    let id = base, n = 2;
    while (rows.some((r) => r.id === id)) id = `${base}${n++}`;
    return id;
  };
  const pinOk = (p: string) => /^\d{4,}$/.test(p);

  const addStaff = async () => {
    const role = newRole === "__other__" ? customRole.trim() : newRole;
    if (!newName.trim() || !role) { setMsg({ ok: false, text: "Fill in the name and role." }); return; }
    if (!pinOk(newPin)) { setMsg({ ok: false, text: "PIN must be at least 4 digits (numbers only)." }); return; }
    setBusy(true);
    const { error } = await supabase.from("staff").insert({ id: uniqueId(newName), name: newName.trim(), role, pin: newPin, active: true });
    setBusy(false);
    if (error) { setMsg({ ok: false, text: "Failed: " + error.message }); return; }
    setMsg({ ok: true, text: `${newName.trim()} added as ${role}. They can log in now. Other screens update next time the app is opened.` });
    setNewName(""); setNewRole(""); setCustomRole(""); setNewPin("");
    load();
  };

  const replaceStaff = async (old: Row) => {
    if (!repName.trim()) { setMsg({ ok: false, text: "Type the new person's name." }); return; }
    if (!pinOk(repPin)) { setMsg({ ok: false, text: "PIN must be at least 4 digits (numbers only)." }); return; }
    if (!confirm(`Replace ${old.name} with ${repName.trim()} as ${old.role}?\n\n${old.name} will be removed. Their old reports keep their name.`)) return;
    setBusy(true);
    const { error } = await supabase.from("staff").insert({ id: uniqueId(repName), name: repName.trim(), role: old.role, pin: repPin, active: true });
    if (error) { setBusy(false); setMsg({ ok: false, text: "Failed: " + error.message }); return; }
    const { error: offErr } = await supabase.from("staff").update({ active: false }).eq("id", old.id);
    setBusy(false);
    if (offErr) { setMsg({ ok: false, text: `${repName.trim()} was added, but switching off ${old.name} failed: ${offErr.message}` }); load(); return; }
    setMsg({
      ok: true,
      text: `${repName.trim()} has replaced ${old.name} as ${old.role}.` + (OUTLET_ROLES.includes(old.role) ? " Note: outlets aren't moved automatically yet — tell Niranjana so she can assign them." : ""),
    });
    setReplacingId(null); setRepName(""); setRepPin("");
    load();
  };

  const setActive = async (r: Row, active: boolean) => {
    if (!active && !confirm(`Remove ${r.name}?\n\nThey won't be able to log in and will disappear from the app. Their old reports stay, and you can bring them back any time.`)) return;
    setBusy(true);
    const { error } = await supabase.from("staff").update({ active }).eq("id", r.id);
    setBusy(false);
    if (error) { setMsg({ ok: false, text: "Failed: " + error.message }); return; }
    setMsg({ ok: true, text: active ? `${r.name} is back and can log in again.` : `${r.name} removed.` });
    load();
  };

  const activeRows = rows.filter((r) => r.active);
  const formerRows = rows.filter((r) => !r.active);

  return (
    <div>
      <div className="mb-6 pb-5 border-b border-zinc-800">
        <h2 className="text-2xl font-black tracking-tight">Manage Staff</h2>
        <p className="text-[11px] font-mono text-zinc-500 uppercase tracking-widest mt-1">Add, replace or remove logins</p>
      </div>

      {msg && (
        <div className={`max-w-2xl mb-5 px-4 py-3 border text-sm ${msg.ok ? "border-green-800 text-green-400" : "border-red-800 text-red-400"}`}>
          {msg.text}
        </div>
      )}

      {/* Add */}
      <div className="bg-[#131316] border border-zinc-800 max-w-2xl p-5 mb-6">
        <p className="text-[11px] font-mono text-zinc-500 uppercase tracking-widest mb-3">Add a new login</p>
        <div className="grid sm:grid-cols-2 gap-3">
          <input className={inputCls} placeholder="Full name" value={newName} onChange={(e) => setNewName(e.target.value)} />
          <select className={inputCls} value={newRole} onChange={(e) => setNewRole(e.target.value)}>
            <option value="">Choose role…</option>
            {roles.filter((r) => r !== "Owner").map((r) => <option key={r} value={r}>{r}</option>)}
            <option value="__other__">Other (type a new role)</option>
          </select>
          {newRole === "__other__" && (
            <input className={inputCls} placeholder="New role name" value={customRole} onChange={(e) => setCustomRole(e.target.value)} />
          )}
          <input className={inputCls} placeholder="PIN (4+ digits)" inputMode="numeric" type="password" value={newPin} onChange={(e) => setNewPin(e.target.value.replace(/\D/g, ""))} />
        </div>
        <button onClick={addStaff} disabled={busy} className={`${btnCls} mt-4 bg-yellow-400 text-black border-yellow-400 font-bold`}>
          {busy ? "Saving…" : "+ Add login"}
        </button>
        <p className="text-[10px] text-zinc-600 mt-3">
          Someone left and this person is taking their place? Use <b>Replace</b> on the old person below instead — the new person gets the same role, screens and report form.
        </p>
      </div>

      {/* Active */}
      <p className="text-[11px] font-mono text-zinc-500 uppercase tracking-widest mb-2">Active logins ({activeRows.length})</p>
      {loading ? (
        <p className="text-sm text-zinc-500">Loading…</p>
      ) : (
        <div className="bg-[#131316] border border-zinc-800 max-w-2xl mb-6">
          {activeRows.map((r) => (
            <div key={r.id} className="px-5 py-3 border-b border-zinc-800 last:border-0">
              <div className="flex items-center justify-between gap-3 flex-wrap">
                <div>
                  <p className="font-semibold text-sm">{r.name}</p>
                  <p className="text-[10px] font-mono text-zinc-600 uppercase tracking-widest">{r.role}</p>
                </div>
                {!PROTECTED.includes(r.id) && r.role !== "Owner" && (
                  <div className="flex gap-2">
                    <button disabled={busy} onClick={() => { setReplacingId(replacingId === r.id ? null : r.id); setRepName(""); setRepPin(""); }} className={`${btnCls} border-zinc-700 text-zinc-300 hover:border-yellow-400 hover:text-yellow-400`}>
                      Replace
                    </button>
                    <button disabled={busy} onClick={() => setActive(r, false)} className={`${btnCls} border-zinc-700 text-zinc-400 hover:border-red-500 hover:text-red-400`}>
                      Remove
                    </button>
                  </div>
                )}
              </div>
              {replacingId === r.id && (
                <div className="mt-3 pt-3 border-t border-zinc-800">
                  <p className="text-[11px] text-zinc-400 mb-2">New person taking over as <b className="text-white">{r.role}</b>:</p>
                  <div className="grid sm:grid-cols-2 gap-3">
                    <input className={inputCls} placeholder="New person's name" value={repName} onChange={(e) => setRepName(e.target.value)} />
                    <input className={inputCls} placeholder="Their PIN (4+ digits)" inputMode="numeric" type="password" value={repPin} onChange={(e) => setRepPin(e.target.value.replace(/\D/g, ""))} />
                  </div>
                  {OUTLET_ROLES.includes(r.role) && (
                    <p className="text-[10px] text-yellow-500 mt-2">This role has outlets. They aren't moved automatically yet — tell Niranjana after replacing.</p>
                  )}
                  <button disabled={busy} onClick={() => replaceStaff(r)} className={`${btnCls} mt-3 bg-yellow-400 text-black border-yellow-400 font-bold`}>
                    {busy ? "Saving…" : `Replace ${r.name}`}
                  </button>
                </div>
              )}
            </div>
          ))}
        </div>
      )}

      {/* Former */}
      {formerRows.length > 0 && (
        <>
          <button onClick={() => setShowFormer(!showFormer)} className="text-[11px] font-mono text-zinc-500 uppercase tracking-widest mb-2 hover:text-zinc-300">
            {showFormer ? "▾ Hide" : "▸ Show"} former staff ({formerRows.length})
          </button>
          {showFormer && <div className="bg-[#131316] border border-zinc-800 max-w-2xl">
            {formerRows.map((r) => (
              <div key={r.id} className="flex items-center justify-between px-5 py-3 border-b border-zinc-800 last:border-0">
                <div>
                  <p className="font-semibold text-sm text-zinc-500">{r.name}</p>
                  <p className="text-[10px] font-mono text-zinc-700 uppercase tracking-widest">{r.role} · removed · old reports kept</p>
                </div>
                <button disabled={busy} onClick={() => setActive(r, true)} className={`${btnCls} border-zinc-800 text-zinc-500 hover:border-green-500 hover:text-green-400`}>
                  Bring back
                </button>
              </div>
            ))}
          </div>}
        </>
      )}
    </div>
  );
}
