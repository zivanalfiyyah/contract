// Uji pengaman status. Jalankan: npx tsx scripts/status-guard-test.ts
import { StatusGuard } from "../status-guard";

let fail = 0;
const ok = (cond: boolean, msg: string) => { console.log(`${cond ? "✓" : "✗"} ${msg}`); if (!cond) fail++; };

const g = new StatusGuard();
const c = (id: string, status: string) => ({ id, status, contractNumber: `N-${id}` });

g.seed([c("a", "Arsip"), c("b", "Draft"), c("d", "Aktif")]);

let list = [c("a", "Draft"), c("b", "Draft"), c("d", "Aktif")];
let r = g.enforce(list);
ok(r.length === 1 && r[0].contractId === "a" && r[0].from === "Arsip" && r[0].to === "Draft", "Arsip → Draft terdeteksi");
ok(list[0].status === "Arsip", "status dikembalikan ke Arsip");

list = [c("a", "OnReview"), c("b", "Draft"), c("d", "FullyApproved")];
r = g.enforce(list);
ok(r.length === 2 && list[0].status === "Arsip" && list[2].status === "Aktif", "Arsip → Review & Aktif → FullyApproved juga dikembalikan");

list = [c("a", "Distribusi"), c("b", "OnReview"), c("d", "Terminated")];
r = g.enforce(list);
ok(r.length === 0 && list[0].status === "Distribusi" && list[1].status === "OnReview" && list[2].status === "Terminated", "alur maju yang sah tidak disentuh (Arsip→Distribusi, Draft→Review, Aktif→Terminated)");

list = [c("a", "Distribusi"), c("b", "OnReview"), c("d", "Terminated"), c("new", "Draft")];
r = g.enforce(list);
ok(r.length === 0 && list[3].status === "Draft", "kontrak baru berstatus Draft tidak terpengaruh");

list = [c("b", "Draft")];
g.enforce(list);
list = [c("b", "Draft")];
r = g.enforce([{ id: "b", status: "Draft" }]);
ok(r.length === 0, "Draft → Draft (kontrak yang belum pernah ditandatangani) bebas");

console.log(fail ? `\n${fail} gagal` : "\nSemua lulus");
process.exit(fail ? 1 : 0);
