'use strict';

function unavailable() {
  return Object.assign(new Error('REGISTRATION_UNAVAILABLE'), { code: 'REGISTRATION_UNAVAILABLE', status: 503 });
}

// Bound the entire asynchronous operation, including DNS and a server that keeps
// sending activity. Phase/idle timeouts alone do not provide that guarantee.
function withDeadline(operation, { timeoutMs, signal } = {}) {
  const controller = new AbortController();
  return new Promise((resolve, reject) => {
    let finished = false;
    const finish = (error, value) => {
      if (finished) return;
      finished = true;
      clearTimeout(timer);
      signal?.removeEventListener('abort', onParentAbort);
      controller.signal.removeEventListener('abort', onAbort);
      error ? reject(error) : resolve(value);
    };
    const onAbort = () => finish(unavailable());
    const onParentAbort = () => controller.abort();
    const timer = setTimeout(() => controller.abort(), timeoutMs);
    controller.signal.addEventListener('abort', onAbort, { once: true });
    signal?.addEventListener('abort', onParentAbort, { once: true });
    if (signal?.aborted) { onParentAbort(); return; }
    Promise.resolve().then(() => {
      if (controller.signal.aborted) throw unavailable();
      return operation(controller.signal);
    }).then(value => finish(null, value), error => finish(error));
  });
}

module.exports = { withDeadline, unavailable };
