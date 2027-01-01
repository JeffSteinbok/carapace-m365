// Preloaded in the generated CLI process. Never contact a broker or Graph.
import https from "node:https";
import http from "node:http";
import { syncBuiltinESMExports } from "node:module";
import { EventEmitter } from "node:events";

const responses = JSON.parse(process.env.MOCK_RESPONSES);
Date.now = () => Date.parse("2027-01-01T12:00:00Z");
globalThis.fetch = () => { throw new Error("Unexpected fetch"); };
http.request = https.request = (url, options, callback) => {
  const req = new EventEmitter();
  let body = "";
  req.write = part => { body += part; };
  req.destroy = () => {};
  req.end = () => {
    const html = options.headers["Content-Type"] === "text/html";
    const payload = String(url).includes("login.microsoftonline.com")
      ? { scope: new URLSearchParams(body).get("scope") }
      : html ? body : body && JSON.parse(body);
    console.error("wire", JSON.stringify({ url, method: options.method, body: payload }));
    const [statusCode, data] = responses.shift() ?? [400, {}];
    const res = Object.assign(new EventEmitter(), { statusCode, resume() {} });
    callback(res);
    if (data) res.emit("data", Buffer.from(typeof data === "string" ? data : JSON.stringify(data)));
    res.emit("end");
    res.emit("close");
  };
  return req;
};
syncBuiltinESMExports();
