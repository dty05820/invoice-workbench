(function () {
  "use strict";

  const alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789";
  const salt = "INVPRO/invoice-pdf/release-v1";
  const key = "invpro_license_v1";
  const combinations = alphabet.length ** 4;

  function checksum(serial) {
    let hash = 2166136261;
    for (const character of salt + ":" + serial) {
      hash = Math.imul(hash ^ character.charCodeAt(0), 16777619);
    }
    return ((hash >>> 0) % combinations).toString(36).toUpperCase().padStart(4, "0");
  }

  function validate(code) {
    const match = String(code).trim().toUpperCase().match(/^INVPRO-([A-Z0-9]{4})-([A-Z0-9]{4})$/u);
    return match !== null && match[2] === checksum(match[1]);
  }

  function generate(count) {
    if (!Number.isSafeInteger(count) || count < 1 || count > combinations) {
      throw new RangeError("生成数量必须是 1 至 " + combinations.toLocaleString("zh-CN") + " 的整数。");
    }
    const used = new Set();
    const bytes = new Uint32Array(Math.min(count, 4096));
    const uniformLimit = 2 ** 32 - (2 ** 32 % combinations);
    while (used.size < count) {
      crypto.getRandomValues(bytes);
      for (const value of bytes) {
        if (value < uniformLimit) used.add(value % combinations);
        if (used.size === count) break;
      }
    }
    return Array.from(used, value => {
      let serial = "";
      for (let index = 0; index < 4; index++) {
        serial = alphabet[value % alphabet.length] + serial;
        value = Math.floor(value / alphabet.length);
      }
      return "INVPRO-" + serial + "-" + checksum(serial);
    });
  }

  globalThis.InvoiceLicense = { key, validate, generate };
})();
