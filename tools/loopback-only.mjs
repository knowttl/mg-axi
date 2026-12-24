// Tests and hand runs must never reach a real vendor system. Loaded by the
// isolated runner, this refuses every TCP or TLS
// connection that is not to a loopback address, in this process and, through
// NODE_OPTIONS, in every Node process it starts.
import net from "node:net";

const GUARD = Symbol.for("mg-axi.loopback-only");
const IMPORT = `--import=${import.meta.url}`;
const LOOPBACK = /^(localhost|127(\.\d{1,3}){3}|::1|::ffff:127(\.\d{1,3}){3})$/i;

if (!net.Socket.prototype[GUARD]) {
  const connect = net.Socket.prototype.connect;
  net.Socket.prototype.connect = function guardedConnect(...args) {
    const first = Array.isArray(args[0]) ? args[0][0] : args[0];
    const target = first !== null && typeof first === "object" ? first : { port: first, host: typeof args[1] === "string" ? args[1] : undefined };
    const host = String(target.host ?? "localhost").replace(/^\[|\]$/g, "");
    if (target.path === undefined && !LOOPBACK.test(host)) {
      throw Object.assign(new Error(`test network guard: refusing a connection to ${host}, tests may reach loopback only`),
        { code: "ERR_TEST_NETWORK_REFUSED" });
    }
    return connect.apply(this, args);
  };
  net.Socket.prototype[GUARD] = true;
}
if (!(process.env.NODE_OPTIONS ?? "").includes(IMPORT)) {
  process.env.NODE_OPTIONS = `${process.env.NODE_OPTIONS ?? ""} ${IMPORT}`.trim();
}
