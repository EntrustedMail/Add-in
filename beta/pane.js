// Message Encryption task pane.
// The pane's only output is a set of internet headers on the draft; the mail gateway reads them and encrypts.
// Written in ES5 on purpose: classic Outlook on older Windows builds can load task panes in an old browser engine.
(function () {
    'use strict';

    var config = window.ADDIN_CONFIG;

    // Header names and values are the contract with the mail gateways. Do not change them here alone.
    var METHODS = {
        portal: {
            name: 'Secure Portal',
            text: 'Recipient signs in to read it. The most secure method.',
            help: 'The message stays in the portal. The recipient gets an email with a link and signs in to read it. The first time, they create a password. Best for highly sensitive messages.',
            headers: { 'x-encryptmethod': 'secureportal', 'x-encryptplugin': 'yes' },
            portalOptions: true
        },
        easy: {
            name: 'Easy-Secure',
            text: 'Recipient opens it with one click, from a unique link.',
            help: 'The recipient gets an email with their own link, which opens the message in a web browser. No account or password is needed. Best for people you write to only now and then.',
            headers: { 'x-encryptmethod': 'secureportal', 'X-easy-secure': 'Y', 'x-encryptplugin': 'yes' },
            portalOptions: true
        },
        tls: {
            name: 'TLS Verify',
            text: 'Recipient reads it in their own inbox. Delivered only over a verified, compliant TLS connection.',
            help: 'The message arrives in the recipient\u2019s own inbox. It is delivered only over a verified, compliant TLS connection, using TLS 1.2 or 1.3. If their mail server does not pass the check, the message goes by a portal method instead. Best for businesses you write to often.',
            headers: { 'x-encryptmethod': 'verifyopportunistic', 'x-em-encrypt': 'yes', 'x-em-verification': 'verify', 'x-encryptplugin': 'yes' },
            portalOptions: false
        }
    };
    var ALL_HEADERS = ['x-encryptmethod', 'X-easy-secure', 'x-encryptplugin', 'x-em-encrypt', 'x-em-verification',
        'X-Portalexpire', 'x-em-psk-expire-period', 'x-readreceipt', 'X-Sendernotify', 'X-Twofactor', 'X-Noforward'];
    var EXPIRY_DAYS = ['1', '2', '3', '4', '5', '6', '7', '10', '15', '20', '25', '30', '45', '60', '90', '120', '180'];
    var TIMEOUT_MS = 15000;
    var UNDO_SECONDS = 5;
    var HELP_PARTS = 5;

    // wanted: what the person picked. saved: what is really on the draft.
    // receipt and notify are '' (never touched, no header), 'Y' or 'N'. noForward is '' or 'Y'.
    var wanted = emptyState();
    var saved = emptyState();
    var busy = false;
    var changedWhileBusy = false;
    var failed = false;
    // True when the person came here from the question Outlook asks on Send (launchevent.js).
    var fromSend = false;
    // True from pressing Send in the pane until Outlook sends, or the person selects Undo.
    var sending = false;
    var countdown;
    var startedAt;
    // The person's own starting choices, or null. Kept in their mailbox (roaming settings).
    var defaults = null;
    // What the message looks like it contains, in words, or ''. Never the text itself.
    var sensitive = '';
    // What the customer's own policies will do with this message (policycheck.js), as a sentence, or ''.
    var policy = '';
    var policyChecking = false;
    // True when somebody outside the company is among the recipients.
    var outside = false;
    // What the customer's admin set in the portal (lookup.js), or null when not known.
    var admin = null;

    function emptyState() { return { method: '', days: '', receipt: '', notify: '', noForward: '' }; }
    function copy(s) { return { method: s.method, days: s.days, receipt: s.receipt, notify: s.notify, noForward: s.noForward }; }
    function el(id) { return document.getElementById(id); }

    function headersFor(s) {
        var out = {}, method = METHODS[s.method], key;
        if (!method) { return out; }
        for (key in method.headers) { out[key] = method.headers[key]; }
        if (method.portalOptions && s.days) {
            out['X-Portalexpire'] = s.days;
            out['x-em-psk-expire-period'] = s.days;
        }
        if (method.portalOptions && s.receipt) { out['x-readreceipt'] = s.receipt; }
        if (config.noForward && method.portalOptions && s.noForward) { out['X-Noforward'] = s.noForward; }
        if (s.notify) { out['X-Sendernotify'] = s.notify; }
        return out;
    }

    function lowerKeys(headers) {
        var out = {}, key;
        for (key in headers) { out[key.toLowerCase()] = String(headers[key]).replace(/^\s+|\s+$/g, ''); }
        return out;
    }

    function stateFrom(headers) {
        var h = lowerKeys(headers), s = emptyState();
        if (h['x-encryptmethod'] === 'verifyopportunistic') { s.method = 'tls'; }
        else if (h['x-encryptmethod'] === 'secureportal') { s.method = h['x-easy-secure'] === 'Y' ? 'easy' : 'portal'; }
        s.days = h['x-portalexpire'] || '';
        s.receipt = h['x-readreceipt'] || '';
        s.notify = h['x-sendernotify'] || '';
        s.noForward = h['x-noforward'] === 'Y' ? 'Y' : '';
        return s;
    }

    function sameHeaders(expected, actual) {
        var a = lowerKeys(expected), b = lowerKeys(actual), i, name;
        for (i = 0; i < ALL_HEADERS.length; i++) {
            name = ALL_HEADERS[i].toLowerCase();
            if ((a[name] || '') !== (b[name] || '')) { return false; }
        }
        return true;
    }

    // Calls Outlook and always answers once, even if Outlook never does. done(ok, value)
    function outlook(action, argument, done) {
        var answered = false;
        function finish(ok, value) {
            if (answered) { return; }
            answered = true;
            clearTimeout(timer);
            done(ok, value);
        }
        var timer = setTimeout(function () { finish(false); }, TIMEOUT_MS);
        try {
            Office.context.mailbox.item.internetHeaders[action](argument, function (result) {
                finish(result.status === Office.AsyncResultStatus.Succeeded, result.value);
            });
        } catch (e) {
            finish(false);
        }
    }

    // Clear, write, then read back. The pane says "on" only for what the read-back shows.
    function save() {
        if (busy) { changedWhileBusy = true; render(); return; }
        busy = true;
        changedWhileBusy = false;
        failed = false;
        render();

        var target = headersFor(wanted);
        outlook('removeAsync', ALL_HEADERS, function (removed) {
            if (!removed) { readBack(target, false); return; }
            if (!target['x-encryptmethod']) { readBack(target, true); return; }
            outlook('setAsync', target, function (written) { readBack(target, written); });
        });
    }

    function readBack(target, ok) {
        outlook('getAsync', ALL_HEADERS, function (read, headers) {
            busy = false;
            if (changedWhileBusy) { save(); return; }
            saved = read ? stateFrom(headers) : null;
            failed = !ok || !read || !sameHeaders(target, headers);
            if (saved && saved.method) { removeReminder(); }
            render();
        });
    }

    // The bar that launchevent.js puts on an unencrypted message.
    function removeReminder() {
        try { Office.context.mailbox.item.notificationMessages.removeAsync('notEncrypted'); } catch (e) { /* there is no bar */ }
    }

    // The customer's service is suspended or cancelled. Not known counts as active.
    function serviceIsOff() { return !!admin && admin.service === 'off'; }

    // The methods this person's policies allow. Not known, or none that this add-in has: all of them.
    function offered() {
        var list = config.methods.filter(function (key) { return !admin || !admin.methods || admin.methods.indexOf(key) >= 0; });
        return list.length ? list : config.methods;
    }
    function isOffered(key) { return offered().indexOf(key) >= 0; }

    function render() {
        var on = !!(saved && saved.method);
        var inactive = serviceIsOff();
        // Left on the draft until the person picks another: taking it off would leave the message unprotected.
        var notAllowed = !!wanted.method && !isOffered(wanted.method);
        var choice = METHODS[wanted.method];
        var key, input, i;
        var status = el('status');

        for (i = 0; i < config.methods.length; i++) {
            key = config.methods[i];
            input = el('m-' + key);
            input.checked = wanted.method === key;
            input.parentNode.className = 'method' + (input.checked ? ' selected' : '');
            input.parentNode.hidden = !isOffered(key);
            el('tag-' + key).hidden = !admin || admin.method !== key;
        }

        status.className = 'status ' + (notAllowed && !busy && !failed && !inactive ? 'off unsent' : on && !busy && !failed && !inactive ? 'on' : inactive || ((fromSend || sensitive || outside) && !choice && !failed) ? 'off unsent' : 'off');
        // The gateway protects it, so there is nothing to warn about.
        if (policy && !on && !choice && !busy && !failed && !inactive) { status.className = 'status on'; }
        if (sensitive && !on && !choice && !busy && !failed && !inactive) { status.className = 'status off unsent alert'; }
        status.title = statusTip(status.className);
        // Points at the methods for as long as nothing is picked.
        el('methodGroup').className = 'methods' + (((choice || on) && !notAllowed) || busy || inactive ? '' : ' choose');
        if (busy) {
            setStatus(choice ? 'Turning on encryption\u2026' : 'Turning off encryption\u2026', 'Wait a moment before you send.');
        } else if (failed) {
            setStatus('Check before you send', !saved ? 'Outlook did not say whether encryption is on.'
                : on ? 'This draft is still set to ' + METHODS[saved.method].name + '.' : 'Encryption is not on for this message.');
        } else if (inactive) {
            setStatus('Encryption is not available', 'Your company\u2019s ' + config.brand + ' service is not active. Ask your IT team or email administrator.' +
                (on ? ' This message may not be encrypted if you send it.' : ''));
        } else if (notAllowed) {
            setStatus('Pick another method', 'Your company\u2019s policies don\u2019t allow ' + choice.name + ' for you. This draft is still set to it until you pick a method below.' +
                (fromSend ? ' Your message has not been sent yet.' : ''));
        } else if (on) {
            setStatus('Encryption is on', 'Sending by ' + METHODS[saved.method].name + '.' + (fromSend ? (canSend() ? ' Your message has not been sent yet.' : ' Now press Send again.') : ''));
        } else if (policy) {
            setStatus(window.POLICY_CHECK.action() === 'quarantine' ? 'Will be held for review' : 'Will be encrypted',
                policy + (fromSend ? ' Your message has not been sent yet.' : '') + ' You can still pick a method below.');
        } else if (fromSend) {
            setStatus('Your message has not been sent', (sensitive ? 'It looks like it contains ' + sensitive + '. ' : '') + (canSend() ? 'Pick a method below, then send it.' : 'Pick a method below, then press Send again.'));
        } else {
            setStatus('No encryption selected', sensitive ? 'Your message looks like it contains ' + sensitive + '. Pick a method to protect it.'
                : outside ? 'This message is going outside your company. Pick a method to protect it.' + (policyChecking ? ' Still checking your attachment.' : '') : 'Pick a method to turn it on.');
        }

        el('error').hidden = !failed;
        el('errorText').textContent = 'Outlook could not save your last change to this message.';

        // Only when the draft really is set to encrypt.
        el('sendRow').hidden = !(on && !notAllowed && !busy && !failed && !inactive && canSend());
        el('sendNow').disabled = sending;
        // Nothing may change the headers while Outlook is sending.
        el('methodGroup').disabled = sending || inactive;
        el('turnOff').hidden = sending || (!choice && !on);
        // Always shown, so people know they exist; greyed out when the method cannot use them.
        setRow('rowDays', 'days', choice && choice.portalOptions && el('days').options.length > 1);
        setRow('rowReceipt', 'receipt', choice && choice.portalOptions);
        setRow('rowNotify', 'notify', choice);
        renderNoForward(choice);
        el('optionsHint').hidden = inactive || !!(choice && choice.portalOptions);
        el('daysHint').hidden = !admin || !admin.sender;
        el('daysHint').textContent = !admin || !admin.sender ? ''
            : el('days').options.length > 1 ? 'Your company allows ' + allowedRange() + '.'
            : 'Your company sets when messages expire.';
        el('optionsHint').textContent = choice
            ? (config.noForward ? 'Expiration, opened notices and blocking forwarding' : 'Expiration and opened notices') + ' work only with ' + portalMethodNames() + '.'
            : 'Pick a method first, then set these.';
        el('days').value = choice && !choice.portalOptions ? '' : wanted.days;
        el('receipt').checked = wanted.receipt === 'Y' && !!(choice && choice.portalOptions);
        el('notify').checked = wanted.notify === 'Y';
        renderDefaults();
    }

    // The admin's block covers every message, so the sender has nothing to choose then.
    function renderNoForward(choice) {
        var blocked = !!admin && admin.forward === 'off';
        var usable = !!(choice && choice.portalOptions);
        el('rowNoForward').hidden = !config.noForward;
        setRow('rowNoForward', 'noForward', usable && !blocked);
        el('noForward').checked = blocked || (usable && wanted.noForward === 'Y');
        el('noForwardHint').hidden = !config.noForward || !blocked;
    }

    function sameState(a, b) {
        return a.method === b.method && a.days === b.days && a.receipt === b.receipt && a.notify === b.notify && a.noForward === b.noForward;
    }

    function renderDefaults() {
        var isDefault = !!defaults && sameState(defaults, wanted);
        el('defaults').hidden = !Office.context.roamingSettings || serviceIsOff() || !(wanted.method || defaults);
        el('defaultsText').hidden = !defaults;
        el('defaultsText').textContent = !defaults ? ''
            : !isOffered(defaults.method) ? 'Your default, ' + METHODS[defaults.method].name + ', is not used: your company\u2019s policies don\u2019t allow it for you.'
            : isDefault ? 'These are your defaults. They are set each time you open this pane on a new message.'
            : 'Your default is ' + METHODS[defaults.method].name + (defaults.days ? ', expiring after ' + dayCount(defaults.days) : '') + '.';
        el('saveDefault').hidden = !wanted.method || isDefault || !isOffered(wanted.method);
        el('clearDefault').hidden = !defaults;
    }

    function readDefaults() {
        var settings = Office.context.roamingSettings;
        var d = settings && settings.get('defaults');
        if (!d || config.methods.indexOf(d.method) < 0) { return null; }
        return { method: d.method, days: d.days || '', receipt: d.receipt || '', notify: d.notify || '', noForward: config.noForward && d.noForward === 'Y' ? 'Y' : '' };
    }

    function keepSetting(name, value) {
        var settings = Office.context.roamingSettings;
        if (value === null) { settings.remove(name); } else { settings.set(name, value); }
        settings.saveAsync(function () { });
    }

    function setRow(row, control, enabled) {
        enabled = enabled && !sending && !serviceIsOff();
        el(control).disabled = !enabled;
        el(row).className = 'row' + (enabled ? '' : ' disabled');
    }

    function portalMethodNames() {
        var names = [], list = offered(), i;
        for (i = 0; i < list.length; i++) {
            if (METHODS[list[i]].portalOptions) { names.push(METHODS[list[i]].name); }
        }
        return names.join(' and ') || 'other methods';
    }

    function statusTip(look) {
        if (look.indexOf('alert') >= 0) { return 'Red: the text looks sensitive and the message is not encrypted. What was found is not stored or sent anywhere.'; }
        if (serviceIsOff()) { return ''; }
        if (policy && !(saved && saved.method)) { return 'Your company\u2019s own policies decide this when you send. The text was checked on our servers and is not stored.'; }
        if (outside && look.indexOf('unsent') >= 0) { return 'Yellow: at least one recipient is outside your company and the message is not encrypted.'; }
        return look.indexOf(' on') >= 0 ? 'Your message is encrypted when you send it.' : '';
    }

    function setStatus(title, body) {
        el('statusTitle').textContent = title;
        el('statusBody').textContent = body;
    }

    function dayCount(days) { return days + (days === '1' ? ' day' : ' days'); }

    function addOption(value, text) {
        var o = document.createElement('option');
        o.value = value;
        o.textContent = text;
        el('days').appendChild(o);
    }

    function addMethod(key) {
        var tag = document.createElement('span');
        el('methods').appendChild(methodCard('m-' + key, 'method', METHODS[key].name, METHODS[key].text, function () {
            wanted.method = key;
            el('sendHint').textContent = '';
            save();
        }));
        el('m-' + key).parentNode.title = METHODS[key].help;
        tag.id = 'tag-' + key;
        tag.className = 'tag';
        tag.hidden = true;
        tag.textContent = 'Recommended by your company';
        el('m-' + key).parentNode.lastChild.appendChild(tag);
    }

    function methodCard(id, group, title, description, onPick) {
        var label = document.createElement('label');
        var input = document.createElement('input');
        var text = document.createElement('span');
        var name = document.createElement('strong');
        var about = document.createElement('span');
        label.className = 'method';
        input.type = 'radio';
        input.name = group;
        input.id = id;
        text.className = 'method-text';
        name.textContent = title;
        about.textContent = description;
        text.appendChild(name);
        text.appendChild(about);
        label.appendChild(input);
        label.appendChild(text);
        input.onchange = onPick;
        return label;
    }

    // The portal shortens anything above its own period, so longer choices are not offered.
    function allowedDays() {
        if (!admin || !admin.sender) { return EXPIRY_DAYS; }
        if (admin.sender === 'off') { return []; }
        return EXPIRY_DAYS.filter(function (d) {
            return (!admin.period || +d <= admin.period) && (!admin.min || +d >= admin.min);
        });
    }

    function allowedRange() {
        var allowed = allowedDays();
        var first = allowed[0], last = allowed[allowed.length - 1];
        return first === last ? dayCount(first) : first + ' to ' + dayCount(last);
    }

    function fillDays() {
        var allowed = allowedDays(), i;
        el('days').textContent = '';
        addOption('', admin && admin.period ? 'Portal default (' + dayCount(String(admin.period)) + ')' : 'Portal default');
        for (i = 0; i < allowed.length; i++) { addOption(allowed[i], 'After ' + dayCount(allowed[i])); }
    }

    // The portal would change a value that is not allowed. Change it here too, so the pane shows what will happen.
    function fitDays(state) {
        var allowed = allowedDays();
        if (!state || !state.days || !admin || !admin.sender || allowed.indexOf(state.days) >= 0) { return state; }
        state = copy(state);
        state.days = allowed.length && admin.min && +state.days < admin.min ? allowed[0] : '';
        return state;
    }

    function useAdminSettings(settings) {
        var before = wanted.days;
        admin = settings;
        fillDays();
        defaults = fitDays(defaults);
        wanted = fitDays(wanted);
        showPromptSwitch();
        fillHelp();
        if (wanted.method && wanted.days !== before) { save(); } else { render(); }
    }

    // The admin can decide for everyone. launchevent.js follows the same rule.
    function showPromptSwitch() {
        var forced = admin && (admin.prompt === 'on' || admin.prompt === 'off');
        el('prompt').disabled = !!forced;
        el('rowPrompt').className = 'row' + (forced ? ' disabled' : '');
        el('prompt').checked = forced ? admin.prompt === 'on' : Office.context.roamingSettings && Office.context.roamingSettings.get('sendPrompt') !== 'off';
        el('promptHint').hidden = !forced || el('rowPrompt').hidden;
    }

    function build() {
        var i;
        for (i = 0; i < config.methods.length; i++) { addMethod(config.methods[i]); }
        fillDays();
        el('days').onchange = function () { wanted.days = this.value; save(); };
        el('receipt').onchange = function () { wanted.receipt = this.checked ? 'Y' : 'N'; save(); };
        el('notify').onchange = function () { wanted.notify = this.checked ? 'Y' : 'N'; save(); };
        el('noForward').onchange = function () { wanted.noForward = this.checked ? 'Y' : ''; save(); };
        el('retry').onclick = save;
        el('sendNow').onclick = sendNow;
        el('undoSend').onclick = undoSend;
        el('skipWait').onclick = skipWait;
        el('turnOff').onclick = function () { wanted = emptyState(); save(); };
        el('saveDefault').onclick = function () { defaults = copy(wanted); keepSetting('defaults', defaults); render(); };
        el('clearDefault').onclick = function () { defaults = null; keepSetting('defaults', null); render(); };
        // Only the version of the add-in that watches Send (launchevent.js) opens the pane with ?prompt=1.
        if (/[?&]prompt=1/.test(window.location.search) && Office.context.roamingSettings) {
            el('rowPrompt').hidden = false;
            el('prompt').onchange = function () { keepSetting('sendPrompt', this.checked ? 'on' : 'off'); };
        }
    }

    // Follow Outlook's own theme, not the computer's.
    function applyTheme() {
        var theme = Office.context.officeTheme;
        var match = theme && /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(theme.bodyBackgroundColor || '');
        if (match && parseInt(match[1], 16) + parseInt(match[2], 16) + parseInt(match[3], 16) < 384) {
            document.body.className = 'dark';
        }
    }

    // Shown until the person presses "Got it". Kept in their mailbox, so once is enough on every computer.
    function showUpgradeNotice() {
        var settings = Office.context.roamingSettings;
        if (!config.upgradeNotice || !settings || settings.get('upgradeNotice') === config.upgradeNotice) { return; }
        el('welcomeSend').hidden = !canSend();
        el('welcomePrompt').hidden = el('rowPrompt').hidden;
        el('upgrade').hidden = false;
        el('upgradeOk').onclick = function () {
            el('upgrade').hidden = true;
            keepSetting('upgradeNotice', config.upgradeNotice);
        };
        el('upgradeHelp').onclick = function () { showHelp(true); };
    }

    // Outlook lets add-ins send from requirement set 1.15.
    function canSend() {
        return Office.context.requirements.isSetSupported('Mailbox', '1.15') && !!Office.context.mailbox.item.sendAsync;
    }

    // Outlook's own Undo Send is out of an add-in's reach, so the wait happens here, before Outlook is asked to send.
    // Closing the pane during the wait means the message is not sent; it stays open in Outlook.
    function sendNow() {
        var end;
        if (sending) { return; }
        sending = true;
        startedAt = new Date().getTime();
        end = startedAt + UNDO_SECONDS * 1000;
        el('sendHint').textContent = 'Keep this pane open until the message is sent.';
        el('sendNow').hidden = true;
        el('countdown').hidden = false;
        el('countText').textContent = 'Sending in ' + UNDO_SECONDS + ' seconds';
        render();
        el('undoSend').focus();
        countdown = setInterval(function () {
            var left = Math.ceil((end - new Date().getTime()) / 1000);
            if (left > 0) { el('countText').textContent = 'Sending in ' + left + (left === 1 ? ' second' : ' seconds'); return; }
            endCountdown();
            sendInOutlook();
        }, 250);
    }

    function endCountdown() {
        clearInterval(countdown);
        el('countdown').hidden = true;
        el('sendNow').hidden = false;
    }

    // The second click of a double-click on the send button can land on Undo or Send now. That is not a choice.
    function tooSoon() { return new Date().getTime() - startedAt < 600; }

    function skipWait() {
        if (tooSoon()) { return; }
        endCountdown();
        sendInOutlook();
    }

    function undoSend() {
        if (tooSoon()) { return; }
        endCountdown();
        sending = false;
        el('sendHint').textContent = 'Not sent. You can keep editing your message.';
        render();
        el('sendNow').focus();
    }

    function sendInOutlook() {
        var timer = setTimeout(notSent, TIMEOUT_MS);
        el('sendHint').textContent = 'Sending\u2026';
        function notSent() {
            clearTimeout(timer);
            if (!sending) { return; }
            sending = false;
            el('sendHint').textContent = 'Outlook has not confirmed the send. If your message is still open, press Send in the message window.';
            render();
        }
        // When it works, Outlook closes the message and this pane with it.
        try {
            Office.context.mailbox.item.sendAsync(function (result) {
                if (result.status !== Office.AsyncResultStatus.Succeeded) { notSent(); }
            });
        } catch (e) { notSent(); }
    }

    function addHelp(title, text) {
        var dt = document.createElement('dt'), dd = document.createElement('dd');
        dt.textContent = title;
        dd.textContent = text;
        el('helpMethods').appendChild(dt);
        el('helpMethods').appendChild(dd);
    }

    // Again when the allowed methods are known.
    function fillHelp() {
        var list = offered(), i;
        el('helpMethods').textContent = '';
        for (i = 0; i < list.length; i++) { addHelp(METHODS[list[i]].name, METHODS[list[i]].help); }
        el('helpExpires').textContent = 'After this many days the recipient can no longer open the message. This and the opened notice work only with ' + portalMethodNames() + '.';
    }

    function buildHelp() {
        var i;
        fillHelp();
        el('helpNoForward').hidden = el('helpNoForwardText').hidden = !config.noForward;
        for (i = 1; i <= HELP_PARTS; i++) { el('fold' + i).onclick = foldHelp; }
        el('help').onclick = function () { showHelp(el('helpPage').hidden); };
        el('helpBack').onclick = function () { showHelp(false); };
        el('version').textContent = 'Version ' + config.version;
        el('diagCopy').onclick = copyDiagnostics;
    }

    // One part open at a time, so the page stays short.
    function foldHelp() {
        var opening = this.getAttribute('aria-expanded') !== 'true', i, open;
        for (i = 1; i <= HELP_PARTS; i++) {
            open = opening && this.id === 'fold' + i;
            el('fold' + i).setAttribute('aria-expanded', String(open));
            el('part' + i).hidden = !open;
        }
        if (opening && this.id === 'fold5') { showDiagnostics(); }
    }

    function mailboxVersion() {
        var minor;
        for (minor = 20; minor > 0; minor--) {
            if (Office.context.requirements.isSetSupported('Mailbox', '1.' + minor)) { return '1.' + minor; }
        }
        return 'unknown';
    }

    // One thing Outlook can't tell must not hide the rest.
    function ask(read) {
        var value;
        try { value = read(); } catch (e) { /* not known */ }
        return value === undefined || value === null || value === '' ? 'unknown' : String(value);
    }

    function describe(s) {
        if (!s || !s.method) { return 'none'; }
        return METHODS[s.method].name + (s.days ? ', ' + s.days + ' days' : '') + (s.receipt === 'Y' ? ', opened notice' : '') +
            (s.notify === 'Y' ? ', confirmation' : '') + (s.noForward === 'Y' ? ', no forwarding' : '');
    }

    // Only facts about the add-in and Outlook. Never the message, its subject or any address.
    function diagnosticLines() {
        var context = window.Office && Office.context || {};
        return [
            'Add-in: ' + config.brand + ' ' + config.version,
            'Time: ' + new Date().toString(),
            'Outlook: ' + ask(function () { return context.mailbox.diagnostics.hostName; }) + ' ' + ask(function () { return context.mailbox.diagnostics.hostVersion; }),
            'Runs on: ' + ask(function () { return context.diagnostics.platform; }) + ', account ' + ask(function () { return context.mailbox.userProfile.accountType; }),
            'Outlook features: Mailbox ' + ask(mailboxVersion),
            'Language: ' + ask(function () { return context.displayLanguage; }),
            'Browser: ' + navigator.userAgent,
            'Encryption on this message: ' + describe(saved) + (failed ? ' (last change was not saved)' : ''),
            'Saved default: ' + describe(defaults),
            'Reminder: ' + ask(function () { return context.roamingSettings.get('sendPrompt') === 'off' ? 'off' : 'on'; }) +
                ', set by admin: ' + (admin && admin.prompt || 'no'),
            'Methods allowed: ' + (admin && admin.methods ? admin.methods.join(', ') : 'not known') + ', recommended: ' + (admin && admin.method || 'none'),
            'Service: ' + (!admin || !admin.service ? 'unknown' : serviceIsOff() ? 'not active' : 'active')
        ];
    }

    function activity() {
        var list;
        try { list = JSON.parse(localStorage.getItem('emActivity') || '[]'); } catch (e) { /* no storage */ }
        return list && list.length ? list : ['none noted'];
    }

    function showDiagnostics() {
        el('diagnostics').value = diagnosticLines().concat('Recent activity:', activity()).join('\n');
        el('diagHint').textContent = '';
    }

    function copyDiagnostics() {
        var copied = false;
        el('diagnostics').focus();
        el('diagnostics').select();
        try { copied = document.execCommand('copy'); } catch (e) { /* not allowed */ }
        el('diagHint').textContent = (copied ? 'Copied. Paste' : 'Press Ctrl+C to copy, then paste') + ' it in your reply to your IT team.';
    }

    // Covers the pane without changing anything on the message.
    function showHelp(open) {
        el('helpPage').hidden = !open;
        el('home').hidden = open;
        el('help').textContent = open ? 'Close help' : 'Help';
        el('help').setAttribute('aria-expanded', String(open));
        el(open ? 'helpTitle' : 'help').focus();
        window.scrollTo(0, 0);
    }

    // Puts the keyboard on the first method, without picking it.
    function focusMethods() {
        var first = el('m-' + (admin && admin.method && isOffered(admin.method) ? admin.method : offered()[0]));
        if (wanted.method || !first) { return; }
        first.focus();
    }

    function cameFromSend(data) {
        if (String(data || '').indexOf('fromSend') < 0) { return; }
        fromSend = true;
        if (!el('helpPage').hidden) { showHelp(false); }
        el('upgrade').hidden = true;
        render();
        focusMethods();
        window.scrollTo(0, 0);
    }

    // The send question passes a note to this pane. Older Outlook versions can't, and then the pane opens as usual.
    // Outlook has no event for typing, so this looks at the subject and the text every three seconds while the pane is open.
    // Only a hint: when Outlook doesn't answer, nothing is shown and the pane works as before.
    function watchContent() {
        var item = Office.context.mailbox.item;
        function next() { setTimeout(look, 3000); }
        function show(found, isOutside) {
            if (found !== sensitive || isOutside !== outside) { sensitive = found; outside = isOutside; render(); }
            next();
        }
        function look() {
            // Nothing to say while encryption is on or being turned on, or when the reminders are off.
            if (busy || sending || wanted.method || reminderIsOff()) { show('', false); return; }
            try {
                readRecipients(item, function (people) {
                    var isOutside = hasOutsider(people);
                    item.subject.getAsync(function (subject) {
                        item.body.getAsync('text', function (body) {
                            // A message that stays inside the company needs no warning.
                            var found = window.POLICY_CHECK.on() || (people.length && !isOutside) ? '' : describeFound(findSensitive([subject.value || '', body.value || ''].join('\n')));
                            show(found, isOutside);
                        });
                    });
                });
            } catch (e) { /* this Outlook can't read the text */ }
        }
        look();
    }
    // The customer's own policies, once there is an address to ask.
    function watchPolicies() {
        window.POLICY_CHECK.watch(Office.context.mailbox.item, function (people) {
            return !sending && !wanted.method && !serviceIsOff() && !reminderIsOff() && hasOutsider(people);
        }, function () {
            policy = window.POLICY_CHECK.sentence();
            policyChecking = window.POLICY_CHECK.checking();
            render();
        }, 0);
    }
    function readRecipients(item, done) {
        var people = [];
        function add(result) { people = people.concat(result.value || []); }
        item.to.getAsync(function (to) {
            add(to);
            item.cc.getAsync(function (cc) {
                add(cc);
                item.bcc.getAsync(function (bcc) { add(bcc); done(people); });
            });
        });
    }
    // The same test as outsiders() in launchevent.js: 'user' and 'distributionList' are in the sender's own organization.
    function hasOutsider(people) {
        var own = addressDomain(Office.context.mailbox.userProfile.emailAddress), i, r;
        for (i = 0; i < people.length; i++) {
            r = people[i];
            if (addressDomain(r.emailAddress) !== own && r.recipientType !== 'user' && r.recipientType !== 'distributionList') { return true; }
        }
        return false;
    }
    function addressDomain(address) { return String(address || '').split('@').pop().toLowerCase(); }
    function reminderIsOff() {
        return !!(admin && admin.prompt ? admin.prompt === 'off' : Office.context.roamingSettings && Office.context.roamingSettings.get('sendPrompt') === 'off');
    }

    function watchForSend() {
        var item = Office.context.mailbox.item;
        try {
            if (item.getInitializationContextAsync) {
                item.getInitializationContextAsync(function (result) {
                    if (result.status === Office.AsyncResultStatus.Succeeded) { cameFromSend(result.value); }
                });
            }
            // The pane was already open when the question came.
            if (Office.context.requirements.isSetSupported('Mailbox', '1.15')) {
                item.addHandlerAsync(Office.EventType.InitializationContextChanged, function (event) {
                    cameFromSend(event.initializationContextData);
                });
            }
        } catch (e) { /* the pane works without it */ }
    }

    // On a phone the pane opens from a received message, and only sets what launchevent.js puts on new messages.
    // Kept as finished headers, so that script needs no copy of METHODS.
    function startPhone() {
        var settings = Office.context.roamingSettings;
        var kept = settings && settings.get('phoneHeaders');
        var list, i;
        if (!settings) { stop('Outlook did not load your settings. Close this panel and open it again.'); return; }
        defaults = readDefaults();
        admin = window.ADMIN_SETTINGS.kept();
        addPhoneMethod('', 'Off', 'New messages are not encrypted automatically.');
        list = offered();
        for (i = 0; i < list.length; i++) {
            addPhoneMethod(list[i], METHODS[list[i]].name, METHODS[list[i]].text);
        }
        showPhone(kept ? stateFrom(kept).method : '');
        el('notice').hidden = true;
        el('phone').hidden = false;
    }

    function addPhoneMethod(key, title, description) {
        el('phoneMethods').appendChild(methodCard('p-' + key, 'phoneMethod', title, description, function () { savePhone(key); }));
    }

    function savePhone(key) {
        var settings = Office.context.roamingSettings;
        var before = settings.get('phoneHeaders');
        var choice = defaults && defaults.method === key ? copy(defaults) : emptyState();
        var answered = false;
        var timer = setTimeout(function () { done(false); }, TIMEOUT_MS);
        choice.method = key;
        // The phone can't show the pane afterwards, so the confirmation email is how the sender knows.
        choice.notify = 'Y';
        function done(ok) {
            if (answered) { return; }
            answered = true;
            clearTimeout(timer);
            el('phoneGroup').disabled = false;
            if (ok) { showPhone(key); return; }
            if (before) { settings.set('phoneHeaders', before); } else { settings.remove('phoneHeaders'); }
            showPhone(before ? stateFrom(before).method : '');
            el('phoneStatus').className = 'status off unsent';
            el('phoneTitle').textContent = 'Your change was not saved';
            el('phoneBody').textContent = 'Check your connection, then pick again.';
        }
        el('phoneGroup').disabled = true;
        el('phoneTitle').textContent = 'Saving\u2026';
        el('phoneBody').textContent = '';
        if (key) { settings.set('phoneHeaders', headersFor(choice)); } else { settings.remove('phoneHeaders'); }
        settings.saveAsync(function (result) { done(result.status === Office.AsyncResultStatus.Succeeded); });
    }

    function showPhone(key) {
        var keys = [''].concat(offered()), notAllowed = !!key && !isOffered(key), i, input;
        for (i = 0; i < keys.length; i++) {
            input = el('p-' + keys[i]);
            input.checked = keys[i] === key;
            input.parentNode.className = 'method' + (input.checked ? ' selected' : '');
        }
        el('phoneStatus').className = 'status ' + (notAllowed ? 'off unsent' : key ? 'on' : 'off');
        el('phoneTitle').textContent = notAllowed ? 'Pick another method' : key ? 'Encryption is on for this phone' : 'Encryption is off for this phone';
        el('phoneBody').textContent = notAllowed ? 'Your company\u2019s policies don\u2019t allow ' + METHODS[key].name + ' for you. New messages are still set to it until you pick another.' : key ? 'New messages go by ' + METHODS[key].name + '.' : 'Pick a method to turn it on.';
    }

    function stop(message) {
        el('notice').textContent = message;
        el('notice').hidden = false;
    }

    function start() {
        var mailbox = Office.context && Office.context.mailbox;
        var headers = mailbox && mailbox.item && mailbox.item.internetHeaders;
        if (mailbox && /[?&]phone=1/.test(window.location.search)) { startPhone(); return; }
        if (!mailbox) { stop('Open this from the ribbon of a new message in Outlook.'); return; }
        if (!Office.context.requirements.isSetSupported('Mailbox', '1.8')) {
            stop('This version of Outlook cannot run the add-in, so it cannot encrypt this message. Update Outlook, or use Outlook on the web.');
            return;
        }
        if (!headers || !headers.setAsync) { stop('Start a new message, a reply or a forward to use encryption.'); return; }

        applyTheme();
        build();
        // The draft may already carry a choice from earlier. Show that, not a blank form.
        outlook('getAsync', ALL_HEADERS, function (ok, found) {
            if (!ok) { stop('Outlook did not answer, so encryption is not set. Close this pane and open it again.'); return; }
            saved = stateFrom(found);
            wanted = copy(saved);
            el('notice').hidden = true;
            el('app').hidden = false;
            defaults = readDefaults();
            admin = window.ADMIN_SETTINGS.kept();
            fillDays();
            defaults = fitDays(defaults);
            showPromptSwitch();
            fillHelp();
            if (!saved.method && defaults && isOffered(defaults.method) && !serviceIsOff()) { wanted = copy(defaults); save(); }
            else { render(); }
            showUpgradeNotice();
            focusMethods();
            watchForSend();
            watchContent();
            watchPolicies();
            window.ADMIN_SETTINGS.refresh(config.lookup, function (settings) {
                // Nothing may change the headers while Outlook is sending. The new answer is kept for next time.
                if (!sending) { useAdminSettings(settings); }
            });
        });
    }

    // Not while only test messages are checked: for everybody else nothing is sent.
    if (window.POLICY_CHECK.on() && !config.draftCheck.onlySubject) {
        el('whyTitle').hidden = el('whyText').hidden = false;
        el('whyTitle').textContent = 'How does Outlook know my message will be encrypted?';
        el('whyText').textContent = 'When you pause while writing to someone outside your company, the add-in sends the subject, text and attachments over an encrypted connection to ' + config.brand + ' and checks them against your company\u2019s own policies. They aren\u2019t stored. Files that are only links, and files over 10 MB, aren\u2019t checked here. Every message is checked again after you send it.';
        el('colorsText').textContent = 'The message is going outside your company without encryption. It goes away when you turn on encryption or when one of your company\u2019s policies will encrypt the message.';
    }
    el('brand').textContent = config.brand;
    buildHelp();
    if (config.learnMoreUrl) {
        el('learnMoreLink').href = config.learnMoreUrl;
        el('learnMore').hidden = false;
    }
    if (config.privacyUrl && config.termsUrl) {
        el('privacyLink').href = config.privacyUrl;
        el('termsLink').href = config.termsUrl;
        el('legal').hidden = false;
    }
    if (config.myMessagesUrl) {
        el('myMessagesLink').href = config.myMessagesUrl;
        el('myMessages').hidden = false;
    }
    if (window.Office) { Office.onReady(start); }
    else { stop('Outlook could not load the add-in. Check your connection, then close this pane and open it again.'); }
}());
