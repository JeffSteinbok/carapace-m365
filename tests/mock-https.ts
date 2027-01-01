import https from "node:https";
import { EventEmitter } from "node:events";
import { vi } from "vitest";

export type MockResponse = [string | Buffer[], number, ((res: NodeJS.EventEmitter, req: NodeJS.EventEmitter) => void)?];
export function mockHttpsSeq(...responses: MockResponse[]) {
  const spy = vi.spyOn(https, "request").mockImplementation(() => { throw new Error("Unexpected Graph request"); });
  for (const [body, status, finish] of responses) {
    const res = new EventEmitter() as NodeJS.EventEmitter & { statusCode: number; resume: () => void; destroy: () => void };
    res.statusCode = status;
    res.destroy = vi.fn();
    res.resume = () => {};
    const req = new EventEmitter() as NodeJS.EventEmitter & { destroy: () => void; end: () => void; write: () => void };
    req.destroy = vi.fn(); req.end = vi.fn(); req.write = vi.fn();
    spy.mockImplementationOnce((_url, _opts, cb) => {
      if (cb) cb(res as Parameters<typeof cb>[0]);
      setTimeout(() => {
        for (const chunk of typeof body === "string" ? [Buffer.from(body)] : body) {
          res.emit("data", chunk);
        }
        if (finish) return finish(res, req);
        res.emit("end");
        res.emit("close");
      }, 0);
      return req as unknown as ReturnType<typeof https.request>;
    });
  }
  return spy;
}
