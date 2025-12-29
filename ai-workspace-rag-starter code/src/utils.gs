/**
 * utils.gs — small helpers only
 */
const Utils = (() => {
  function nowIso_() {
    return new Date().toISOString();
  }

  function log_(type, details) {
    console.log(JSON.stringify({ type, details, ts: nowIso_() }));
  }

  function sleep_(ms) {
    Utilities.sleep(ms);
  }

  return { log_, sleep_ };
})();
