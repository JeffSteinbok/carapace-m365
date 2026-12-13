import { createServer } from "node:http";
import { once } from "node:events";
import { expect, it } from "vitest";
import { nodeHttpRequest } from "@carapace/m365-graph-auth";

it.each(["content-length", "connection-close", "chunked"])(
  "aborts an oversized %s response before the server finishes",
  async framing => {
    const server = createServer((_, res) => {
      if (framing === "content-length") res.setHeader("Content-Length", "10");
      if (framing === "connection-close") {
        res.useChunkedEncodingByDefault = false;
        res.setHeader("Connection", "close");
      }
      if (framing === "chunked") res.setHeader("Transfer-Encoding", "chunked");
      res.write("abc");
      res.write("é"); // Five UTF-8 bytes across two writes. Leave the response open.
    });
    server.listen(0, "127.0.0.1");
    await once(server, "listening");
    try {
      const address = server.address();
      if (!address || typeof address === "string") throw new Error("Expected TCP address");
      await expect(nodeHttpRequest({
        method: "GET", url: `http://127.0.0.1:${address.port}/`, maxResponseBytes: 4,
      })).rejects.toThrow("response exceeded 4 bytes");
    } finally {
      server.closeAllConnections();
      server.close();
    }
  },
);
