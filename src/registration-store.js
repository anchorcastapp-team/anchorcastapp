'use strict';

const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { problem, registrationFailure } = require('./registration-service');

function createRegistrationStore({ filePath, getHardwareId, verifyToken, fsImpl = fs, now = Date.now }) {
  function loadRegistration(strict = false) {
    try {
      if (fsImpl.statSync(filePath).size > 262144) throw new Error('Registration file is too large');
      const data = JSON.parse(fsImpl.readFileSync(filePath, 'utf8'));
      if (!data || typeof data !== 'object' || Array.isArray(data)) throw new Error('Invalid registration data');
      return data;
    } catch (error) {
      if (error.code === 'ENOENT') return null;
      if (strict) throw problem('REGISTRATION_STATE_CORRUPT');
      return null;
    }
  }

  function saveRegistration(data) {
    const temp = filePath + '.' + crypto.randomBytes(8).toString('hex') + '.tmp';
    let fd;
    try {
      fsImpl.mkdirSync(path.dirname(filePath), { recursive: true });
      fd = fsImpl.openSync(temp, 'wx', 0o600);
      fsImpl.writeFileSync(fd, JSON.stringify(data, null, 2) + '\n', 'utf8');
      fsImpl.fsyncSync(fd);
      fsImpl.closeSync(fd); fd = undefined;
      fsImpl.renameSync(temp, filePath);
    } catch (_) {
      throw problem('REGISTRATION_SAVE_FAILED');
    } finally {
      if (fd !== undefined) { try { fsImpl.closeSync(fd); } catch (_) {} }
      try { fsImpl.unlinkSync(temp); } catch (_) {}
    }
  }

  function verified(data, hwId) {
    try { return data?.registered === true && data?.token && data?.email && verifyToken(data.token, data.email, hwId); }
    catch (_) { return false; }
  }

  function getRegistrationStatus() {
    const hwId = getHardwareId();
    const data = loadRegistration();
    if (!verified(data, hwId)) return { registered: false, hwId };
    return { registered: true, hwId, fullName: data.fullName || '', email: data.email,
      registeredAt: data.registeredAt || null, churchName: data.churchName || '' };
  }

  function getEmailSentState() {
    const data = loadRegistration();
    const email = data?.pendingEmail;
    if (data?.emailSent === true && !data.registered && typeof email === 'string' && /^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(email)) {
      return { sent: true, email, fullName: data.pendingName || '', church: data.pendingChurch || '' };
    }
    return { sent: false };
  }

  function saveEmailSentState(fullName, email, churchName) {
    if (typeof email !== 'string' || !/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(email.trim())) throw problem('REGISTRATION_INVALID_INPUT');
    const data = loadRegistration(true) || {};
    saveRegistration({ ...data, emailSent: true, pendingEmail: email.trim().toLowerCase(),
      pendingName: String(fullName || '').trim(), pendingChurch: String(churchName || '').trim(), emailSentAt: now() });
  }

  function activateRegistration(fullName, email, token, churchName) {
    try {
      const hwId = getHardwareId();
      const proof = verifyToken(token, email, hwId);
      if (!proof) return { success: false, code: 'REGISTRATION_INVALID_TOKEN', error: 'This registration link is invalid or belongs to another device. Request a new email from this computer.' };
      const signed = typeof proof === 'object' ? proof : null;
      const data = { ...(loadRegistration(true) || {}), registered: true, emailSent: false,
        pendingEmail: null, pendingName: null, pendingChurch: null, token,
        fullName: signed?.fullName || String(fullName || '').trim(),
        email: signed?.email || String(email || '').trim().toLowerCase(),
        churchName: signed ? signed.churchName : String(churchName || '').trim(), hwId, registeredAt: now() };
      saveRegistration(data);
      return { success: true, fullName: data.fullName, email: data.email };
    } catch (error) { return registrationFailure(error); }
  }

  return { loadRegistration, saveRegistration, getRegistrationStatus, getEmailSentState, saveEmailSentState, activateRegistration };
}

module.exports = { createRegistrationStore };
