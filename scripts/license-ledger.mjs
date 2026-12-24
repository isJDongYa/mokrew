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
import { mkdirSync, readFileSync, existsSync, writeFileSync, renameSync, rmSync, rmdirSync } from 'node:fs';
import { join } from 'node:path';
import { randomUUID } from 'node:crypto';

// Keep only allocation facts on the signing machine. A copy of an existing
// document may be exported again, but cannot consume the same allowance twice.
export function reserveOrder(directory, order, fingerprint) {
  const file = join(directory,'allocations.json');
  const lock = join(directory,'.issuing');
  const staged = join(directory,randomUUID()+'.tmp');
  mkdirSync(lock,{mode:0o700});
  try {
    const records = existsSync(file) ? JSON.parse(readFileSync(file,'utf8')) : [];
    const previous = records.find(r=>r.order===order.order);
    if (previous) {
      if (previous.fingerprint !== fingerprint) throw new Error('订单号已用于其他授权');
      return;
    }
    const a = order.internal;
    const row = {order:order.order,group:order.group,from:order.from,until:order.until,
      free:a?.free ?? 0,crossing:a?.transition?.firstCrossing,fingerprint};
    const group = records.filter(r=>r.group===row.group);
    if (row.crossing && group.some(r=>r.crossing && row.crossing !== r.crossing))
      throw new Error('同一控制组不能重复享受首次越线过渡期');
    const concurrent = group.filter(r=>r.until>=row.from && r.from<=row.until);
    for (const day of [row.from,...concurrent.map(r=>r.from).filter(d=>d>row.from)]) {
      const total = concurrent.reduce((n,r)=>n+(day>=r.from && day<=r.until ? r.free : 0),row.free);
      if (total>20) throw new Error('同一控制组同时有效的免费额度不得超过 20 席');
    }
    writeFileSync(staged,JSON.stringify([...records,row])+'\n',{flag:'wx',mode:0o600});
    renameSync(staged,file);
  } finally {
    rmSync(staged,{force:true});
    rmdirSync(lock);
  }
}
