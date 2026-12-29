(function (root) {
  'use strict';
  function parseActivationLink(value) {
    if (typeof value !== 'string' || value.length > 16384) throw new Error('Paste the complete activation link from your registration email.');
    let url;
    try { url = new URL(value.trim()); } catch (_) { throw new Error('Paste the complete activation link from your registration email.'); }
    if (!((url.protocol === 'anchorcast:' && url.hostname === 'register') ||
          (url.protocol === 'https:' && /\/activate\.html$/.test(url.pathname)))) {
      throw new Error('Use the AnchorCast activation link from your registration email.');
    }
    const params = new URLSearchParams(url.hash.slice(1) || url.search.slice(1));
    const token = params.get('token') || '';
    const email = params.get('email') || '';
    const hwId = params.get('hwId') || '';
    if (token.length > 8192 || !/^(?:[a-fA-F0-9]{64}|ac2\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+)$/.test(token) ||
        !/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(email) || (hwId && !/^GP-(?:[A-F0-9]{4}-){3}[A-F0-9]{4}$/.test(hwId))) {
      throw new Error('The activation link is incomplete. Request a new registration email.');
    }
    return { token, email, hwId, fullName: (params.get('name') || '').slice(0, 160), churchName: (params.get('church') || '').slice(0, 240) };
  }

  function bind(document, api, onSuccess) {
    const button = document.getElementById('activateLinkBtn');
    const field = document.getElementById('activationLinkInput');
    const status = document.getElementById('activationLinkStatus');
    if (!button || !field || !status) return;
    button.addEventListener('click', async () => {
      if (button.disabled) return;
      button.disabled = true;
      status.textContent = 'Checking activation link…';
      try {
        if (!api?.activateRegistration) throw new Error('The registration update is incomplete. Please reinstall the current AnchorCast update.');
        const input = parseActivationLink(field.value);
        if (input.hwId && input.hwId !== await api.getHardwareId()) throw new Error('This link belongs to a different computer. Request a registration email from this computer.');
        const result = await api.activateRegistration(input.fullName, input.email, input.token, input.churchName);
        if (!result?.success) throw new Error(result?.error || 'The activation link could not be verified.');
        field.value = '';
        status.textContent = 'Registration complete. Your registered features are available.';
        if (onSuccess) onSuccess(result);
      } catch (error) { status.textContent = error.message || 'Registration could not finish. Please try again.'; }
      finally { button.disabled = false; }
    });
  }
  const exported = { parseActivationLink, bind };
  if (typeof module === 'object' && module.exports) module.exports = exported;
  else root.AnchorCastRegistrationLink = exported;
})(typeof window === 'object' ? window : globalThis);
