/**
 * Unit tests for the Marionette client and frame codec.
 *
 * The frame codec is pure; the socket client is exercised against a tiny
 * in-process fake server that speaks the Marionette packet format, so we can
 * test session setup and the `{value}` unwrap without Thunderbird.
 *
 * Run just this file:
 *   node --test --test-concurrency=1 tests/tb-compat-marionette.test.mjs
 */

import test from "node:test";
import assert from "node:assert/strict";
import { createServer } from "node:net";
import {
  decodePacket,
  encodePacket,
  MarionetteClient,
} from "../scripts/tb-compat/marionette.mjs";

test("encodePacket writes a byte-length-prefixed JSON packet", () => {
  assert.equal(
    encodePacket([1, "ping", {}]).toString("utf8"),
    '13:[1,"ping",{}]',
  );
});

test("encodePacket counts UTF-8 bytes, not characters", () => {
  const packet = encodePacket(["héllo"]);
  const header = packet.subarray(0, packet.indexOf(0x3a)).toString("ascii");
  assert.equal(Number(header), Buffer.byteLength('["héllo"]', "utf8"));
});

test("decodePacket round-trips a single packet", () => {
  const message = [1, "WebDriver:ExecuteScript", { script: "return 1;", args: [] }];
  const decoded = decodePacket(encodePacket(message));
  assert.deepEqual(decoded.message, message);
  assert.equal(decoded.rest.length, 0);
});

test("decodePacket round-trips non-ASCII payloads (byte length, not UTF-16)", () => {
  const message = [1, "ok", { value: "héllo 日本 🚀" }];
  const decoded = decodePacket(encodePacket(message));
  assert.deepEqual(decoded.message, message);
});

test("decodePacket returns null until the packet is complete", () => {
  const packet = encodePacket([2, "ping", { value: "hello world" }]);
  for (let i = 0; i < packet.length; i++) {
    assert.equal(decodePacket(packet.subarray(0, i)), null);
  }
  assert.deepEqual(decodePacket(packet).message, [2, "ping", { value: "hello world" }]);
});

test("decodePacket consumes one packet and returns the remainder", () => {
  const first = encodePacket([1, "a", {}]);
  const second = encodePacket([2, "b", {}]);
  const decoded = decodePacket(Buffer.concat([first, second]));
  assert.deepEqual(decoded.message, [1, "a", {}]);
  assert.deepEqual(decodePacket(decoded.rest).message, [2, "b", {}]);
});

test("decodePacket rejects an invalid length prefix", () => {
  assert.throws(
    () => decodePacket(Buffer.from("nope:[]", "ascii")),
    /Invalid Marionette packet length/,
  );
});

// A minimal fake Marionette server: handshake, then echo command results.
async function startFakeServer() {
  const server = createServer((socket) => {
    socket.write(encodePacket({ applicationType: "gecko", marionetteProtocol: 3 }));
    let buffer = Buffer.alloc(0);
    socket.on("data", (chunk) => {
      buffer = Buffer.concat([buffer, chunk]);
      for (;;) {
        const decoded = decodePacket(buffer);
        if (!decoded) {
          break;
        }
        buffer = decoded.rest;
        const [, id, name, params] = decoded.message;
        if (name === "WebDriver:NewSession") {
          socket.write(encodePacket([1, id, null, { sessionId: "s1", capabilities: {} }]));
        } else if (name === "WebDriver:ExecuteScript") {
          socket.write(encodePacket([1, id, null, { value: { echo: params.args } }]));
        } else {
          socket.write(encodePacket([1, id, null, { value: null }]));
        }
      }
    });
  });
  await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
  return { server, port: server.address().port };
}

test("MarionetteClient opens a session and unwraps script results", async (t) => {
  const { server, port } = await startFakeServer();
  t.after(() => server.close());

  const client = new MarionetteClient({ port, timeoutMs: 5000 });
  await client.connect();

  const session = await client.newSession();
  assert.equal(session.sessionId, "s1");

  await client.setContext("chrome");

  // Non-ASCII args exercise the byte-correct codec over the socket.
  const value = await client.executeScript("return 1;", ["héllo 🚀"]);
  assert.deepEqual(value, { echo: ["héllo 🚀"] });

  client.close();
});
