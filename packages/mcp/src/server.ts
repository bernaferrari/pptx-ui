import { createInterface } from "node:readline";
import { callMcpTool, listMcpTools } from "./tools.js";

interface JsonRpcRequest {
  jsonrpc?: string;
  id?: string | number | null;
  method?: string;
  params?: Record<string, unknown>;
}

function write(message: Record<string, unknown>): void {
  process.stdout.write(`${JSON.stringify(message)}\n`);
}

export async function handleMcpMessage(message: JsonRpcRequest): Promise<Record<string, unknown> | undefined> {
  if (!message.method) return undefined;
  if (message.method.startsWith("notifications/")) return undefined;

  const id = message.id ?? null;
  try {
    if (message.method === "initialize") {
      return {
        jsonrpc: "2.0",
        id,
        result: {
          protocolVersion: "2024-11-05",
          capabilities: { tools: { listChanged: false } },
          serverInfo: { name: "pptx-ui", version: "0.0.0-alpha.3" },
        },
      };
    }
    if (message.method === "tools/list") {
      return { jsonrpc: "2.0", id, result: { tools: listMcpTools() } };
    }
    if (message.method === "tools/call") {
      const params = message.params ?? {};
      const name = String(params.name ?? "");
      const args = (params.arguments ?? {}) as Record<string, unknown>;
      const result = await callMcpTool(name, args);
      return { jsonrpc: "2.0", id, result };
    }
    if (message.method === "ping") {
      return { jsonrpc: "2.0", id, result: {} };
    }
    return {
      jsonrpc: "2.0",
      id,
      error: { code: -32601, message: `Method not found: ${message.method}` },
    };
  } catch (error) {
    return {
      jsonrpc: "2.0",
      id,
      error: { code: -32000, message: error instanceof Error ? error.message : String(error) },
    };
  }
}

export function createMcpStdioServer(): { close(): void } {
  const reader = createInterface({ input: process.stdin, crlfDelay: Infinity });
  const onLine = async (line: string): Promise<void> => {
    const trimmed = line.trim();
    if (!trimmed) return;
    let message: JsonRpcRequest;
    try {
      message = JSON.parse(trimmed) as JsonRpcRequest;
    } catch {
      write({ jsonrpc: "2.0", id: null, error: { code: -32700, message: "Parse error" } });
      return;
    }
    const response = await handleMcpMessage(message);
    if (response) write(response);
  };
  reader.on("line", (line) => {
    void onLine(line);
  });
  return {
    close() {
      reader.close();
    },
  };
}

export function startMcpStdioServer(): void {
  createMcpStdioServer();
}
