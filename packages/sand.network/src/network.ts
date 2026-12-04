function request(input: string | URL | Request, init?: RequestInit): Promise<Response> {
  return fetch(input, init);
}
export const network = Object.freeze({ request });
export type NetworkEnvironment = typeof network;
