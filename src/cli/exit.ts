/**
 * Exits the CLI once stdout and stderr have flushed.
 *
 * On Linux and macOS, writes to a pipe are asynchronous: what does not fit in
 * the pipe buffer (64 KiB) waits in Node's queue, and process.exit() drops it.
 * So a large --json result read through a pipe (`| jq`, or a parent process
 * reading stdout) arrives cut off. Write callbacks run in order, so the
 * callback of an empty write runs after everything written before it. If the
 * reader has gone (`| head`), the callback gets the error and we exit anyway.
 */
export function exitAfterFlush(code: number): void {
  const streams = [process.stdout, process.stderr];
  let pending = streams.length;
  for (const stream of streams) {
    stream.write('', () => {
      pending -= 1;
      if (pending === 0) process.exit(code);
    });
  }
}
