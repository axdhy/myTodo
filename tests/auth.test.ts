import test from "node:test";
import assert from "node:assert/strict";
import { authorizationError, challengeFor } from "../src/sync/auth";
test("PKCE S256 matches RFC 7636 appendix B", async () => {
  assert.equal(
    await challengeFor("dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk"),
    "E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM",
  );
});
test("registration errors omit private diagnostics", () => {
  for (const code of [50011, 7000218]) {
    const message = authorizationError(
      {
        error: "invalid_client",
        error_description: "AADSTS" + code + ": private",
      },
      400,
    );
    assert.ok(message.includes("AADSTS" + code));
    assert.doesNotMatch(message, /private/);
  }
});

test("prefer the specific Microsoft error without exposing diagnostics", () => {
  const message = authorizationError(
    { error_codes: [90023], error_description: "AADSTS9002326: private" },
    400,
  );
  assert.match(message, /AADSTS9002326/);
  assert.doesNotMatch(message, /private/);
});
