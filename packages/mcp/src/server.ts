import { readFileSync } from "node:fs";
import { createInterface } from "node:readline";
import { McpToolHost, isMcpToolName, type McpToolHostOptions } from "./tools.js";

/** Newest first. The server answers with the client's version when it is listed here. */
export const SUPPORTED_PROTOCOL_VERSIONS = Object.freeze(["2025-06-18", "2025-03-26", "2024-11-05"]);
export const MCP_SERVER_VERSION: string = JSON.parse(
  readFileSync(new URL("../package.json", import.meta.url), "utf8"),
).version;

const INSTRUCTIONS = [
  "PPTX UI edits PowerPoint decks as semantic trees with stable IDs.",
  "For a new deck, start with plan_deck or search_library. Use component_reference and read_template for examples or create_from_template for a new TSX file. Use review_deck and contact_sheet before export.",
  "Workflow: open_deck → inspect_deck (get IDs and the revision) → edit_deck with that baseRevision → render_slide (look at the PNG) and check_deck → save_deck to write the source file, or export_deck for a .pptx.",
  "Every path is relative to the workspace root; files outside it are refused. read_guide explains authoring and the patch format.",
].join(" ");

interface JsonRpcMessage {
  readonly jsonrpc?: unknown;
  readonly id?: string | number | null;
  readonly method?: unknown;
  readonly params?: unknown;
}

type JsonRpcResponse = Record<string, unknown>;

const PARSE_ERROR = -32700;
const INVALID_REQUEST = -32600;
const METHOD_NOT_FOUND = -32601;
const INVALID_PARAMS = -32602;
const INTERNAL_ERROR = -32603;

function errorResponse(id: string | number | null, code: number, message: string): JsonRpcResponse {
  return { jsonrpc: "2.0", id, error: { code, message } };
}

export interface McpServer {
  /** Handle one parsed JSON-RPC message or batch. Returns undefined for notifications. */
  handle(message: unknown): Promise<JsonRpcResponse | JsonRpcResponse[] | undefined>;
  readonly host: McpToolHost;
}

export function createMcpServer(options: McpToolHostOptions = {}): McpServer {
  const host = new McpToolHost(options);
  let queue: Promise<unknown> = Promise.resolve();

  async function handleOne(message: unknown): Promise<JsonRpcResponse | undefined> {
    if (typeof message !== "object" || message === null || Array.isArray(message)) {
      return errorResponse(null, INVALID_REQUEST, "Request must be a JSON-RPC object.");
    }
    const request = message as JsonRpcMessage;
    const id = request.id ?? null;
    const isNotification = request.id === undefined;
    if (typeof request.method !== "string") {
      // Responses to server-initiated requests are not used by this server.
      return isNotification ? undefined : errorResponse(id, INVALID_REQUEST, "Request is missing a method.");
    }
    if (request.method.startsWith("notifications/")) return undefined;
    const params = (typeof request.params === "object" && request.params !== null ? request.params : {}) as Record<
      string,
      unknown
    >;

    try {
      switch (request.method) {
        case "initialize": {
          const requested = typeof params.protocolVersion === "string" ? params.protocolVersion : undefined;
          const protocolVersion =
            requested !== undefined && SUPPORTED_PROTOCOL_VERSIONS.includes(requested)
              ? requested
              : SUPPORTED_PROTOCOL_VERSIONS[0];
          return {
            jsonrpc: "2.0",
            id,
            result: {
              protocolVersion,
              capabilities: { tools: { listChanged: false } },
              serverInfo: { name: "pptx-ui", title: "PPTX UI", version: MCP_SERVER_VERSION },
              instructions: `${INSTRUCTIONS} Workspace: ${host.workspace.root}`,
            },
          };
        }
        case "ping":
          return { jsonrpc: "2.0", id, result: {} };
        case "tools/list":
          return { jsonrpc: "2.0", id, result: { tools: host.listTools() } };
        case "tools/call": {
          const name = params.name;
          if (typeof name !== "string" || !isMcpToolName(name)) {
            return errorResponse(id, INVALID_PARAMS, `Unknown tool: ${String(name)}`);
          }
          const args = params.arguments ?? {};
          if (typeof args !== "object" || args === null || Array.isArray(args)) {
            return errorResponse(id, INVALID_PARAMS, "Tool arguments must be an object.");
          }
          return { jsonrpc: "2.0", id, result: await host.call(name, args as Record<string, unknown>) };
        }
        default:
          return isNotification
            ? undefined
            : errorResponse(id, METHOD_NOT_FOUND, `Method not found: ${request.method}`);
      }
    } catch (error) {
      return errorResponse(id, INTERNAL_ERROR, error instanceof Error ? error.message : String(error));
    }
  }

  return {
    host,
    handle(message) {
      // Serialize every request: tools mutate shared deck state and clients
      // may pipeline calls without waiting for earlier responses.
      const run = async () => {
        if (Array.isArray(message)) {
          if (message.length === 0) return errorResponse(null, INVALID_REQUEST, "Batch must not be empty.");
          const responses: JsonRpcResponse[] = [];
          for (const item of message) {
            const response = await handleOne(item);
            if (response) responses.push(response);
          }
          return responses.length > 0 ? responses : undefined;
        }
        return handleOne(message);
      };
      const result = queue.then(run, run);
      queue = result.catch(() => undefined);
      return result;
    },
  };
}

export interface McpStdioServerOptions extends McpToolHostOptions {
  readonly input?: NodeJS.ReadableStream;
  readonly output?: NodeJS.WritableStream;
}

export function createMcpStdioServer(options: McpStdioServerOptions = {}): {
  close(): void;
  readonly server: McpServer;
} {
  const server = createMcpServer(options);
  const output = options.output ?? process.stdout;
  const write = (message: unknown) => {
    output.write(`${JSON.stringify(message)}\n`);
  };
  const reader = createInterface({ input: options.input ?? process.stdin, crlfDelay: Infinity });
  reader.on("line", (line) => {
    const trimmed = line.trim();
    if (!trimmed) return;
    let message: unknown;
    try {
      message = JSON.parse(trimmed);
    } catch {
      write(errorResponse(null, PARSE_ERROR, "Parse error"));
      return;
    }
    void server.handle(message).then((response) => {
      if (response) write(response);
    });
  });
  return { server, close: () => reader.close() };
}

export function startMcpStdioServer(options: McpStdioServerOptions = {}): void {
  createMcpStdioServer(options);
}
