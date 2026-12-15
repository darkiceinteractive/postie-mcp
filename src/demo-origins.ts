// The release harness uses a separate fixed loopback pair at build time. Never trust request or binding values for these origins.
declare const POSTIE_TEST_PORTS: boolean;
const checking = typeof POSTIE_TEST_PORTS !== "undefined" && POSTIE_TEST_PORTS;
export const demoOrigin = checking ? "http://127.0.0.1:18791" : "http://127.0.0.1:8791";
export const fakeOrigin = checking ? "http://127.0.0.1:18792" : "http://127.0.0.1:8792";
