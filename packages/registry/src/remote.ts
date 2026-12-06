import { lookup } from "node:dns";
import { get } from "node:https";
import { BlockList, isIP } from "node:net";

const nonPublic = new BlockList();
for (const [address, prefix] of [
  ["0.0.0.0", 8],
  ["10.0.0.0", 8],
  ["100.64.0.0", 10],
  ["127.0.0.0", 8],
  ["169.254.0.0", 16],
  ["172.16.0.0", 12],
  ["192.0.0.0", 24],
  ["192.0.2.0", 24],
  ["192.168.0.0", 16],
  ["198.18.0.0", 15],
  ["198.51.100.0", 24],
  ["203.0.113.0", 24],
  ["224.0.0.0", 3],
] as const)
  nonPublic.addSubnet(address, prefix);

const publicIPv6 = new BlockList();
publicIPv6.addSubnet("2000::", 3, "ipv6");
for (const [address, prefix] of [
  ["2001::", 23],
  ["2001:db8::", 32],
  ["2002::", 16],
  ["3fff::", 20],
] as const) {
  nonPublic.addSubnet(address, prefix, "ipv6");
}

function isPublicAddress(address: string): boolean {
  if (isIP(address) === 4) return !nonPublic.check(address);
  return isIP(address) === 6 && publicIPv6.check(address, "ipv6") && !nonPublic.check(address, "ipv6");
}

export function readRemoteRegistryFile(location: string): Promise<Uint8Array> {
  const url = new URL(location);
  const hostname = url.hostname.replace(/^\[|\]$/gu, "");
  if (url.protocol !== "https:" || url.username || url.password)
    throw new Error("Remote registries require HTTPS without credentials.");
  if (isIP(hostname) && !isPublicAddress(hostname)) throw new Error("Remote registry address must be public.");
  const limit = 10 * 1024 * 1024;

  return new Promise((resolve, reject) => {
    const request = get(
      url,
      {
        agent: false,
        signal: AbortSignal.timeout(15_000),
        lookup(host, options, callback) {
          lookup(host, { all: true }, (error, addresses) => {
            if (error) return callback(error, "", 0);
            const first = addresses[0];
            if (!first || addresses.some(({ address }) => !isPublicAddress(address))) {
              return callback(new Error("Remote registry address must be public."), "", 0);
            }
            if (options.all) callback(null, addresses);
            else callback(null, first.address, first.family);
          });
        },
      },
      (response) => {
        if (response.statusCode !== 200) {
          response.destroy();
          reject(new Error(`Registry request failed (${response.statusCode}) for ${url.origin}.`));
          return;
        }
        if (Number(response.headers["content-length"]) > limit) {
          response.destroy();
          reject(new Error("Registry response is too large."));
          return;
        }
        const chunks: Buffer[] = [];
        let bytes = 0;
        response.on("data", (chunk: Buffer) => {
          bytes += chunk.byteLength;
          if (bytes > limit) response.destroy(new Error("Registry response is too large."));
          else chunks.push(chunk);
        });
        response.once("end", () => resolve(Buffer.concat(chunks, bytes)));
        response.once("error", reject);
      },
    );
    request.once("error", reject);
  });
}
