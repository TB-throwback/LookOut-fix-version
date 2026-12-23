/**
 * Minimal Marionette client for driving Thunderbird (Phase B).
 *
 * Marionette is Gecko's built-in automation protocol. Thunderbird exposes it on
 * 127.0.0.1:2828 when launched with `--marionette`. The wire format is simple:
 * each packet is `<byteLength>:<json>` where `<byteLength>` is the UTF-8 length
 * of the JSON payload.
 *
 *   - On connect the server sends a handshake object:
 *     `{"applicationType":"gecko","marionetteProtocol":3}`.
 *   - The client sends commands `[0, <id>, "<name>", <params>]` (ids start at 1).
 *   - The server replies `[1, <id>, <error>, <body>]`.
 *
 * We only need chrome-scope script execution, which is enough to seed messages
 * into a local folder and read the message's attachment list.
 *
 * The frame codec is dependency-free and unit-tested; the socket client is
 * exercised in CI against a real Thunderbird.
 */

import { createConnection } from "node:net";

// Message type bytes (see remote/marionette/message.sys.mjs).
export const COMMAND_TYPE = 0;
export const RESPONSE_TYPE = 1;

// Encode a packet. The length prefix is the UTF-8 byte length of the JSON
// payload, so the codec works on Buffers (not JS strings, whose length is in
// UTF-16 units and would corrupt non-ASCII payloads).
export function encodePacket(message) {
  const json = Buffer.from(JSON.stringify(message), "utf8");
  return Buffer.concat([Buffer.from(`${json.length}:`, "ascii"), json]);
}

// Decode one packet from the front of `buffer` (a Buffer). Returns
// { message, rest }, or null when the buffer does not yet hold a complete
// packet.
export function decodePacket(buffer) {
  const colon = buffer.indexOf(0x3a); // ":"
  if (colon < 0) {
    return null;
  }
  const header = buffer.subarray(0, colon).toString("ascii");
  const length = Number(header);
  if (!Number.isInteger(length) || length < 0) {
    throw new Error(`Invalid Marionette packet length: ${header}`);
  }
  const start = colon + 1;
  const end = start + length;
  if (buffer.length < end) {
    return null;
  }
  const json = buffer.subarray(start, end).toString("utf8");
  return { message: JSON.parse(json), rest: buffer.subarray(end) };
}

export class MarionetteClient {
  constructor({ host = "127.0.0.1", port = 2828, timeoutMs = 30000 } = {}) {
    this.host = host;
    this.port = port;
    this.timeoutMs = timeoutMs;
    this.socket = null;
    this.buffer = Buffer.alloc(0);
    this.nextId = 1;
    this.pending = new Map();
    this.sessionId = null;
    this.handshake = null;
  }

  connect() {
    return new Promise((resolve, reject) => {
      const socket = createConnection({ host: this.host, port: this.port });
      let settled = false;
      const timer = setTimeout(() => {
        if (!settled) {
          settled = true;
          socket.destroy();
          reject(new Error(`Timed out connecting to Marionette at ${this.host}:${this.port}`));
        }
      }, this.timeoutMs);

      socket.on("connect", () => {
        this.socket = socket;
      });
      socket.on("data", (chunk) => {
        this.buffer = Buffer.concat([this.buffer, chunk]);
        try {
          this.#drain();
        } catch (error) {
          socket.destroy();
          if (!settled) {
            settled = true;
            clearTimeout(timer);
            reject(error);
          }
        }
        if (!settled && this.handshake) {
          settled = true;
          clearTimeout(timer);
          resolve(this.handshake);
        }
      });
      socket.on("error", (error) => {
        if (!settled) {
          settled = true;
          clearTimeout(timer);
          reject(error);
        }
      });
    });
  }

  #drain() {
    for (;;) {
      const decoded = decodePacket(this.buffer);
      if (!decoded) {
        return;
      }
      this.buffer = decoded.rest;
      const message = decoded.message;

      // The handshake is an object (`{applicationType, marionetteProtocol}`);
      // asynchronous events are not `Response.Type` (1).
      if (!Array.isArray(message) || message[0] !== RESPONSE_TYPE) {
        if (this.handshake === null) {
          this.handshake = message;
        }
        if (process.env.MARIONETTE_DEBUG) {
          console.error("[marionette] event:", JSON.stringify(message));
        }
        continue;
      }

      // Response packet: [type, id, error, body].
      const [, id, error, body] = message;
      const entry = this.pending.get(id);
      if (!entry) {
        if (process.env.MARIONETTE_DEBUG) {
          console.error("[marionette] unmatched response:", JSON.stringify(message));
        }
        continue;
      }
      this.pending.delete(id);
      clearTimeout(entry.timer);
      if (error) {
        const err = new Error(
          typeof error === "object" ? `${error.error}: ${error.message}` : String(error),
        );
        err.marionette = error;
        entry.reject(err);
      } else {
        entry.resolve(body);
      }
    }
  }

  send(name, params = {}) {
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error(`Marionette command timed out: ${name}`));
      }, this.timeoutMs);
      this.pending.set(id, { resolve, reject, timer });
      // Command packet: [type, id, name, params].
      this.socket.write(encodePacket([COMMAND_TYPE, id, name, params]));
    });
  }

  async newSession(capabilities = {}) {
    const body = await this.send("WebDriver:NewSession", { capabilities });
    if (body && body.sessionId) {
      this.sessionId = body.sessionId;
    }
    return body;
  }

  setContext(value) {
    return this.send("Marionette:SetContext", { value });
  }

  async executeScript(script, args = [], { async = false } = {}) {
    const name = async ? "WebDriver:ExecuteAsyncScript" : "WebDriver:ExecuteScript";
    const body = await this.send(name, { script, args });
    // WebDriver wraps results as { value }.
    return body && typeof body === "object" && "value" in body ? body.value : body;
  }

  async quit() {
    try {
      await this.send("Marionette:Quit", { flags: ["eForceQuit"] });
    } catch {
      // The process may already be gone.
    }
  }

  close() {
    if (this.socket) {
      this.socket.destroy();
      this.socket = null;
    }
  }
}
