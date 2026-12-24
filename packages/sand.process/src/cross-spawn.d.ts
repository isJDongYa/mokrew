// cross-spawn 7 exposes the Node child_process.spawn overloads without bundled declarations.
declare module 'cross-spawn' {
  import { spawn } from 'node:child_process';
  export = spawn;
}
