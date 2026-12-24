/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
function request(input: string | URL | Request, init?: RequestInit): Promise<Response> {
  return fetch(input, init);
}
export const network = Object.freeze({ request });
export type NetworkEnvironment = typeof network;
