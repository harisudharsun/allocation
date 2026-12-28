// Browser side of the local server's API.
async function call(method, url, body) {
  const res = await fetch(url, { method, cache: 'no-store', headers: body && { 'Content-Type': 'application/json' }, body: body && JSON.stringify(body) });
  const data = await res.json().catch(() => null);
  if (!res.ok) throw new Error(data?.error || `Request failed (${res.status})`);
  return data;
}

export function createLocalClient() {
  let expected;
  return {
    info: {},
    async readTable() {
      const data = await call('GET', '/api/table');
      Object.assign(this.info, { source: data.source, user: data.user, canSend: data.canSend });
      expected = data;
      return data;
    },
    addRow: (values) => call('POST', '/api/rows', { values }),
    updateRow(address, rowNumber, values) {
      const header = Number(/!\D+(\d+)/.exec(address)[1]);
      return call('PATCH', '/api/rows', { rowNumber, values, expected: expected.values[rowNumber - header] });
    },
    async sendMail(message) {
      const result = await call('POST', '/api/mail', message);
      if (result.sent) return result;
      const link = document.createElement('a');
      link.href = URL.createObjectURL(new Blob([result.eml], { type: 'message/rfc822' }));
      link.download = 'allocation-notification.eml';
      link.click();
      setTimeout(() => URL.revokeObjectURL(link.href), 10000);
      return result;
    },
  };
}
