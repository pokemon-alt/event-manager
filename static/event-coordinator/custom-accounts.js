'use strict';

window.createCoordinatorCustomListDialog = function ({root, apply, useSaved, clear}) {
  const get = id => root.querySelector('#ec-custom-' + id);
  const dialog = get('account-dialog');
  const form = get('form');
  const text = get('email-text');
  const status = get('status');
  const applyButton = get('apply');
  const savedButton = get('use-saved');
  const clearButton = get('clear');
  const cancel = get('cancel');
  const maximumEntries = 100000;
  const emailPattern = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

  let busy = false;
  let request = 0;

  function withoutPasswords(value) {
    return value.replace(/:[^\r\n]*/g, '');
  }

  function readEmails(value) {
    const emails = [], seen = new Set(), invalid = [];
    let lineNumber = 0, invalidCount = 0;
    for (const part of value.matchAll(/[^\r\n]*(?:\r\n?|\n|$)/g)) {
      lineNumber++;
      const email = part[0].trim();
      if (!email) continue;
      if (email.length > 254 || !emailPattern.test(email)) {
        invalidCount++;
        if (invalid.length < 6) invalid.push(lineNumber);
        continue;
      }
      const key = email.normalize('NFKC').trim().toLowerCase();
      if (seen.has(key)) continue;
      if (emails.length === maximumEntries) return {error: 'A custom list can have up to 100,000 email addresses.'};
      seen.add(key);
      emails.push(email);
    }
    if (invalidCount) {
      const locations = invalid.join(', ') + (invalidCount > invalid.length ? ` and ${invalidCount - invalid.length} more` : '');
      return {error: `Check the email ${invalidCount === 1 ? 'address on line' : 'addresses on lines'} ${locations}.`};
    }
    return emails.length ? {emails} : {error: 'Enter at least one email address.'};
  }

  function updateControls() {
    text.disabled = savedButton.disabled = clearButton.disabled = cancel.disabled = busy;
    applyButton.disabled = busy || !text.value.trim();
  }

  function clearMessage() {
    text.removeAttribute('aria-invalid');
    status.textContent = '';
  }

  function eraseDraft() {
    request++;
    busy = false;
    text.value = '';
    clearMessage();
    updateControls();
  }

  function close() {
    eraseDraft();
    if (dialog.open) dialog.close();
  }

  async function commit(change) {
    if (!dialog.open || busy) return;
    const token = ++request;
    busy = true;
    updateControls();
    try {
      await change();
      if (token === request) close();
    } catch {
      if (token === request) {
        busy = false;
        status.textContent = 'Could not update the custom list. Try again.';
        updateControls();
      }
    }
  }

  text.addEventListener('paste', event => {
    const value = event.clipboardData?.getData('text/plain');
    if (!value?.includes(':')) return;
    event.preventDefault();
    text.setRangeText(withoutPasswords(value), text.selectionStart, text.selectionEnd, 'end');
    clearMessage();
    updateControls();
  });
  text.addEventListener('input', () => {
    clearMessage();
    updateControls();
  });
  form.addEventListener('submit', event => {
    event.preventDefault();
    if (busy || !dialog.open) return;
    text.value = withoutPasswords(text.value);
    const result = readEmails(text.value);
    if (result.error) {
      text.setAttribute('aria-invalid', 'true');
      status.textContent = result.error;
      updateControls();
      text.focus();
      return;
    }
    clearMessage();
    commit(() => apply(result.emails));
  });
  savedButton.addEventListener('click', () => commit(useSaved));
  clearButton.addEventListener('click', () => commit(clear));
  cancel.addEventListener('click', close);
  dialog.addEventListener('cancel', event => {
    event.preventDefault();
    if (!busy) close();
  });
  dialog.addEventListener('close', () => { if (!dialog.open) eraseDraft(); });
  window.addEventListener('pagehide', close);

  return {
    open(emails, active, {savedLabel = 'Use saved accounts'} = {}) {
      if (dialog.open) return;
      eraseDraft();
      text.value = emails.join('\n');
      savedButton.textContent = savedLabel;
      savedButton.hidden = !active;
      clearButton.hidden = !emails.length;
      updateControls();
      dialog.showModal();
    },
    close,
  };
};
