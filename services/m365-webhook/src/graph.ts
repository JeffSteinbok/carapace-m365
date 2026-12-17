import { graphId, graphError, graphRequest, type GraphTokenManager } from "@carapace/m365-graph-auth";
import { GRAPH_BASE } from "./config.js";

const MAIL_READ = ["Mail.Read"] as const;

export interface GraphMessage {
  id: string;
  subject?: string;
  from?: { emailAddress?: { name?: string; address?: string } };
  receivedDateTime?: string;
  bodyPreview?: string;
  body?: { content?: string; contentType?: string };
  hasAttachments?: boolean;
  internetMessageHeaders?: Array<{ name: string; value: string }>;
}

export interface GraphAttachment {
  id: string;
  name?: string;
  contentType?: string;
  isInline?: boolean;
  contentId?: string;
  contentBytes?: string;
  size?: number;
}

export interface GraphSubscription {
  id: string;
  expirationDateTime: string;
  resource: string;
  changeType: string;
  notificationUrl: string;
  clientState: string;
}

export class GraphClient {
  constructor(private readonly tokens: GraphTokenManager) {}

  async fetchMessage(messageId: string): Promise<GraphMessage> {
    const select =
      "id,subject,from,receivedDateTime,bodyPreview,body,hasAttachments,internetMessageHeaders";
    return this.requestJson<GraphMessage>(
      "GET",
      `/me/messages/${graphId(messageId)}?$select=${select}`,
      undefined,
      "Graph message fetch",
    );
  }

  async fetchAttachments(messageId: string): Promise<GraphAttachment[]> {
    const response = await this.requestJson<{ value?: GraphAttachment[] }>(
      "GET",
      `/me/messages/${graphId(messageId)}/attachments`,
      undefined,
      "Graph attachment fetch",
      200, 72 * 1024 * 1024, // 50 MiB as base64 plus metadata
    );
    return response.value ?? [];
  }

  async createSubscription(options: {
    notificationUrl: string;
    clientState: string;
    expirationDateTime: string;
  }): Promise<GraphSubscription> {
    return this.requestJson<GraphSubscription>(
      "POST",
      "/subscriptions",
      {
        changeType: "created",
        notificationUrl: options.notificationUrl,
        resource: "me/mailFolders/inbox/messages",
        expirationDateTime: options.expirationDateTime,
        clientState: options.clientState,
      },
      "Graph subscription creation",
      201,
    );
  }

  async renewSubscription(
    subscriptionId: string,
    expirationDateTime: string,
  ): Promise<GraphSubscription> {
    return this.requestJson<GraphSubscription>(
      "PATCH",
      `/subscriptions/${graphId(subscriptionId)}`,
      { expirationDateTime },
      "Graph subscription renewal",
    );
  }

  async deleteSubscription(subscriptionId: string): Promise<void> {
    const token = await this.tokens.getAccessToken(MAIL_READ);
    const response = await graphRequest({
      method: "DELETE",
      url: `${GRAPH_BASE}/subscriptions/${graphId(subscriptionId)}`,
      headers: { Authorization: `Bearer ${token}`, Accept: "application/json" },
      maxResponseBytes: 1024 * 1024,
    });
    if (response.status === 401) this.tokens.invalidate(MAIL_READ);
    if (response.status !== 204 && response.status !== 404) {
      throw graphError(response.status, response.body, "Graph subscription deletion");
    }
  }

  private async requestJson<T>(
    method: string,
    path: string,
    body: unknown,
    operation: string,
    expectedStatus = 200,
    maxResponseBytes = 8 * 1024 * 1024,
  ): Promise<T> {
    const token = await this.tokens.getAccessToken(MAIL_READ);
    const serialized = body === undefined ? undefined : JSON.stringify(body);
    const headers: Record<string, string> = {
      Authorization: `Bearer ${token}`,
      Accept: "application/json",
    };
    if (serialized !== undefined) {
      headers["Content-Type"] = "application/json";
      headers["Content-Length"] = String(Buffer.byteLength(serialized));
    }
    const response = await graphRequest({
      method, url: `${GRAPH_BASE}${path}`, headers, body: serialized, maxResponseBytes,
    });
    if (response.status === 401) this.tokens.invalidate(MAIL_READ);
    if (response.status !== expectedStatus) throw graphError(response.status, response.body, operation);
    try {
      return JSON.parse(response.body.toString("utf8")) as T;
    } catch {
      throw new Error(`${operation} returned invalid JSON`);
    }
  }
}
