// Runs when the person presses Send. Asks once if the message goes outside the company with no encryption set.
// Written in ES5, in one file, with no page: classic Outlook runs it without a browser.
// No "a ? b : c" either: older classic Outlook then refuses to load the file.
// If something can't be checked in time, it asks instead of sending quietly. The person can always choose Send Anyway.
function onMessageSendHandler(event) {
    'use strict';
    var item = Office.context.mailbox.item;
    var finished = false;
    var recipients = [];
    var text = [];
    var waiting = 6;
    var policies = policiesOn();
    var files = [];
    var sender = '';
    var kept = null;
    var listsRead = 0;
    var headersRead = false;
    var encrypted = false;
    var inactive = false;
    // Outlook complains to the person after 5 seconds, so decide with what is known before that.
    var timer = setTimeout(decide, 4000);

    function allow() { finish({ allowEvent: true }); }
    function finish(answer) {
        if (finished) { return; }
        finished = true;
        clearTimeout(timer);
        if (answer.allowEvent) { note('send: no question'); } else { note('send: asked'); }
        event.completed(answer);
    }
    // Runs step if Outlook answered. An answer that failed counts as "not known".
    function answered(step) {
        return function (result) {
            if (finished) { return; }
            try {
                if (result.status === Office.AsyncResultStatus.Succeeded) { step(result.value); }
            } catch (e) { /* not known */ }
            waiting -= 1;
            if (waiting === 0) { decide(); }
        };
    }
    function addList(list) {
        recipients = recipients.concat(list);
        listsRead += 1;
        // Nobody outside the company: no need to wait for the rest.
        if (listsRead === 3 && !outsiders(recipients).length) { allow(); }
    }
    function willBeProtected() {
        return !!kept && !!kept.action && new Date().getTime() - kept.at < 600000 && text.length === 2 && kept.print === window.POLICY_CHECK.fingerprint(sender, text[0], text[1], files);
    }

    function decide() {
        var found;
        if (finished) { return; }
        try {
            if (inactive) { decideInactive(); return; }
            found = outsiders(recipients);
            // The gateway will protect it, and the bar said so. Only when nothing changed since that answer.
            if (found.length && willBeProtected()) { allow(); return; }
            if (found.length) { ask(found); } else if (listsRead === 3) { allow(); } else { askUnknown(); }
        } catch (e) { askUnknown(); }
    }

    function ask(found) {
        var shown = found.slice(0, 2).join(', ').substring(0, 200);
        var more = '';
        if (found.length > 2) { more = ' and ' + (found.length - 2) + ' more'; }
        var content = describeFound(findSensitive(text.join('\n')));
        if (headersRead && content) { stop('It looks like it contains ' + content + ', and it is going outside your company without encryption, to ' + shown + more + '.', 'It looks like it contains ' + content); }
        else if (headersRead) { stop('It is going outside your company without encryption, to ' + shown + more + '.'); }
        else { stop('It is going outside your company to ' + shown + more + ', and we could not check in time whether encryption is on.'); }
    }
    // The service is off, so there is nothing to choose. Only a message that is set to be encrypted needs a warning.
    function decideInactive() {
        if (headersRead && !encrypted) { allow(); return; }
        if (listsRead === 3 && !outsiders(recipients).length) { allow(); return; }
        finish({
            allowEvent: false,
            errorMessage: 'Your message has not been sent yet. Your company\'s encryption service is not active, so this message may not be encrypted. Ask your IT team before you send it.',
            cancelLabel: 'Open encryption',
            commandId: 'msgComposeOpenPaneButton'
        });
    }
    function askUnknown() {
        stop('We could not check in time whether it is going outside your company without encryption.');
    }
    // warning: the part of the reason to show in bold, where Outlook can.
    function stop(reason, warning) {
        var message = 'Your message has not been sent yet. ' + reason +
            ' To protect it, click "Choose encryption", pick a method, then send it.';
        var answer = {
            allowEvent: false,
            errorMessage: message,
            cancelLabel: 'Choose encryption',
            commandId: 'msgComposeOpenPaneButton',
            // Tells the pane why it was opened, so it can say what to do next.
            contextData: '{"fromSend":true}'
        };
        // An address can hold signs that Markdown reads as formatting. Then only the plain text is given.
        if (warning && !/[*`\\\[\]<>~|#]/.test(message)) { answer.errorMessageMarkdown = message.replace(warning, '**' + RED_DOT + warning + '**'); }
        finish(answer);
    }

    try {
        inactive = serviceIsOff();
        if (reminderIsOff() && !inactive) { allow(); return; }
        // Asked all at once, because each question to Outlook takes time. Decides when all have answered.
        item.internetHeaders.getAsync(['x-encryptmethod'], answered(function (headers) {
            var name;
            headersRead = true;
            for (name in headers) { if (headers[name]) { encrypted = true; } }
            if (encrypted && !inactive) { allow(); }
        }));
        item.to.getAsync(answered(addList));
        item.cc.getAsync(answered(addList));
        item.bcc.getAsync(answered(addList));
        if (policies) {
            waiting += 3;
            item.from.getAsync(answered(function (value) { sender = value.emailAddress; }));
            item.getAttachmentsAsync(answered(function (list) { files = list; }));
            item.sessionData.getAsync('policyCheck', answered(function (value) { kept = JSON.parse(value); }));
        }
        // The subject first, then the body: willBeProtected() needs them in that order.
        item.subject.getAsync(answered(function (value) { text[0] = value || ''; }));
        item.body.getAsync('text', answered(function (value) { text[1] = value || ''; }));
    } catch (e) {
        askUnknown();
    }
}

// The admin's choice (kept by the pane, see lookup.js) goes before the person's own.
function reminderIsOff() {
    var settings = Office.context.roamingSettings;
    var admin = settings.get('adminSettings');
    if (admin && admin.prompt === 'on') { return false; }
    if (admin && admin.prompt === 'off') { return true; }
    return settings.get('sendPrompt') === 'off';
}

// The customer's service is suspended or cancelled, as the portal last told the pane. Not known counts as active.
function serviceIsOff() {
    var admin = Office.context.roamingSettings.get('adminSettings');
    return !!admin && admin.service === 'off';
}

function addressDomain(address) { return String(address || '').split('@').pop().toLowerCase(); }

function outsiders(list) {
    var own = addressDomain(Office.context.mailbox.userProfile.emailAddress);
    var found = [], i, r;
    for (i = 0; i < list.length; i++) {
        r = list[i];
        // 'user' and 'distributionList' are people and lists in the sender's own organization.
        if (addressDomain(r.emailAddress) !== own && r.recipientType !== 'user' && r.recipientType !== 'distributionList') {
            found.push(r.emailAddress || r.displayName);
        }
    }
    return found;
}

// Outlook gives the bar no colours or bold, so a circle shows how serious it is:
// yellow for an outside address, red when the text also looks sensitive.
// Classic Outlook (the one without a page) draws both circles in gray, so there the words have to do it.
var YELLOW_DOT = '\uD83D\uDFE1 ';
var RED_DOT = '\uD83D\uDD34 ';
if (typeof document === 'undefined') { YELLOW_DOT = ''; RED_DOT = ''; }

// ---- What the text contains ----
// The same rules as our mail gateway at its "Standard" level, for Social Security and card numbers. The gateway also
// counts a person's name near a spaced number, and reads attachments. Here nothing leaves Outlook, and what is found is
// never stored. Finding nothing does not mean that the message is safe.

// SAMPLE words, until the customer's own list can be looked up in the portal.
// Not words like "confidential": those are in the footer of many ordinary messages.
var KEYWORDS = ['account number', 'routing number', 'date of birth', 'passport number'];

// Numbers printed in examples and used by developers. The gateway ignores them too.
var EXAMPLE_SSNS = ['123456789', '078051120', '219099999', '457555462', '111111111', '222222222', '333333333', '444444444', '555555555', '777777777', '888888888'];
var EXAMPLE_CARDS = ['4111111111111111', '4242424242424242', '4012888888881881', '4000056655665556', '5555555555554444', '5105105105105100',
    '2223003122003222', '378282246310005', '371449635398431', '6011111111111117', '6011000990139424', '3530111333300000', '30569309025904', '38520000023237'];
var SSN_WORDS = /\b(ssns?|ss ?#|ss no|social security|soc\.? sec)/i;
var CARD_WORDS = /\b(card|visa|mastercard|amex|american express|discover|cvv|cvc|expir\w*|exp)\b|\b(0[1-9]|1[0-2])\/(20)?\d\d\b/i;
var LABEL_BEFORE = /\b(invoice|inv|tracking|order|po|p\.o\.|ref|reference|ticket|case|quote|part|serial)\s*(number|num|no\.?|id)?\s*[#:.]?\s*$/i;

function near(text, start, end, distance) { return text.substring(Math.max(0, start - distance), start) + ' ~ ' + text.substring(end, end + distance); }

function hasSsn(text) {
    var pattern = /\d{3}([- ]?)\d{2}\1\d{4}/g;
    var match, start, end, digits, labelled;
    while ((match = pattern.exec(text))) {
        start = match.index;
        end = start + match[0].length;
        digits = match[0].replace(/\D/g, '');
        // Part of a longer number, or a number that is never given out.
        if (/\d[-.]?$/.test(text.substring(start - 2, start)) || /^[-.]?\d/.test(text.substring(end, end + 2))) { pattern.lastIndex = start + 1; continue; }
        if (/^(000|666|9)/.test(digits) || digits.substring(3, 5) === '00' || digits.substring(5) === '0000' || EXAMPLE_SSNS.indexOf(digits) >= 0) { continue; }
        labelled = LABEL_BEFORE.test(text.substring(Math.max(0, start - 30), start));
        if (match[1] === '-' && !labelled) { return true; }
        if (match[1] && SSN_WORDS.test(near(text, start, end, 195))) { return true; }
        if (!match[1] && SSN_WORDS.test(near(text, start, end, 100))) { return true; }
    }
    return false;
}

function luhn(digits) {
    var sum = 0, i, d;
    for (i = 0; i < digits.length; i++) {
        d = Number(digits.charAt(digits.length - 1 - i));
        if (i % 2 === 1) { d *= 2; }
        if (d > 9) { d -= 9; }
        sum += d;
    }
    return sum % 10 === 0;
}

function isCard(digits) {
    var n = digits.length, four = Number(digits.substring(0, 4)), two = Number(digits.substring(0, 2)), known = false;
    if (digits.charAt(0) === '4') { known = n === 13 || n === 16 || n === 19; }
    if ((two >= 51 && two <= 55) || (four >= 2221 && four <= 2720)) { known = n === 16; }
    if (two === 34 || two === 37) { known = n === 15; }
    if (four === 6011 || two === 65 || (four >= 6440 && four <= 6499)) { known = n === 16 || n === 19; }
    if ((four >= 3000 && four <= 3059) || two === 36 || two === 38) { known = n === 14; }
    if (four >= 3528 && four <= 3589) { known = n === 16; }
    return known && luhn(digits) && EXAMPLE_CARDS.indexOf(digits) < 0;
}

// Looks at each run of digits, and at every row of whole groups in it: a date or a code may stand right before the card number.
function hasCard(text) {
    var pattern = /\d(?:[ -]?\d){12,}/g;
    var match, groups, from, to, digits, start, end;
    while ((match = pattern.exec(text))) {
        groups = match[0].split(/[ -]/);
        start = match.index;
        for (from = 0; from < groups.length; from++) {
            digits = '';
            end = start - 1;
            for (to = from; to < groups.length && digits.length < 19; to++) {
                digits += groups[to];
                end += groups[to].length + 1;
                if (digits.length >= 13 && isCard(digits) &&
                    (!LABEL_BEFORE.test(text.substring(Math.max(0, start - 30), start)) || CARD_WORDS.test(near(text, start, end, 300)))) { return true; }
            }
            start += groups[from].length + 1;
        }
    }
    return false;
}

function findKeyword(text) {
    var padded = ' ' + text.toLowerCase().replace(/[^a-z0-9]+/g, ' ') + ' ', i;
    for (i = 0; i < KEYWORDS.length; i++) {
        if (padded.indexOf(' ' + KEYWORDS[i].toLowerCase().replace(/[^a-z0-9]+/g, ' ') + ' ') >= 0) { return KEYWORDS[i]; }
    }
    return '';
}

// Off since 29 Dec 2026: warnings come back when they can follow each customer's own policies. The same switch is in
// contentcheck.js.
var FIXED_RULES = false;

// True when the customer's own policies are asked for (policycheck.js).
// Classic Outlook loads only this file, so there it is always false.
function policiesOn() { return typeof window !== 'undefined' && !!window.POLICY_CHECK && window.POLICY_CHECK.on(); }

// The names of what was found, never the numbers themselves.
function findSensitive(text) {
    var found = [], keyword;
    if (!FIXED_RULES) { return found; }
    try {
        text = String(text).substring(0, 300000).replace(/[\u00a0\u2007\u202f]/g, ' ').replace(/[\u2010-\u2015\u2212]/g, '-');
        if (hasSsn(text)) { found.push('a Social Security number'); }
        if (hasCard(text)) { found.push('a card number'); }
        keyword = findKeyword(text);
        if (keyword) { found.push('"' + keyword.substring(0, 30) + '"'); }
    } catch (e) { /* a check that breaks finds nothing */ }
    return found;
}
function describeFound(found) { return found.slice(0, 2).join(' and '); }

function readText(item, add) {
    item.subject.getAsync(add);
    item.body.getAsync('text', add);
}

// Notes what the add-in did on this computer, for the diagnostics report in Help. No addresses and no message content.
// Classic Outlook on Windows has no storage here, and then nothing is noted.
var VERSION = '3.21.0';
function note(text) {
    var list;
    try {
        list = JSON.parse(localStorage.getItem('emActivity') || '[]');
        list.push(new Date().toISOString().substring(0, 19) + 'Z ' + VERSION + ' ' + text);
        localStorage.setItem('emActivity', JSON.stringify(list.slice(-30)));
    } catch (e) { /* no storage */ }
}
function problem(result) {
    if (result && result.error) { return 'failed (' + (result.error.code || result.error.name) + ')'; }
    return 'failed';
}

// While the message is being written: shows a bar on it when it goes outside the company without encryption.
// Only a reminder. If anything can't be checked it leaves the bar as it is, because onMessageSendHandler still asks.
// why: what made it look, for the notes. Calls done() once.
// A bar the person closed doesn't come back until it has something else to say, or the recipients change.
var BAR_ENDED = 'ended';
var BAR_OUTSIDE = 'outside';
var closedBar = '';
function wasClosed(kind) {
    // Closing the bar that says more also closes the shorter one.
    return !!closedBar && (kind === closedBar || (kind === BAR_OUTSIDE && closedBar === BAR_ENDED));
}
function updateReminder(why, done) {
    'use strict';
    var item = Office.context.mailbox.item;
    var finished = false;
    var recipients = [];
    var text = [];
    var encrypted = false;
    var inactive = false;
    var waiting = 6;
    var timer = setTimeout(function () { finish('no answer from Outlook'); }, 10000);

    function finish(outcome) {
        if (finished) { return; }
        finished = true;
        clearTimeout(timer);
        note(why + ': ' + outcome);
        done();
    }
    function answered(step) {
        return function (result) {
            if (finished) { return; }
            if (result.status !== Office.AsyncResultStatus.Succeeded) { finish('check ' + problem(result)); return; }
            try {
                step(result.value);
                waiting -= 1;
                if (waiting === 0) { show(); }
            } catch (e) { finish('check failed'); }
        };
    }
    function addList(list) { recipients = recipients.concat(list); }
    // The bar matters more than its wording, so text that can't be read counts as nothing found.
    function addText(result) {
        if (finished) { return; }
        if (result.status === Office.AsyncResultStatus.Succeeded) { text.push(result.value); }
        waiting -= 1;
        if (waiting === 0) { try { show(); } catch (e) { finish('check failed'); } }
    }

    function show() {
        var content;
        var kind = BAR_OUTSIDE;
        var message = YELLOW_DOT + 'This message is going outside your company without encryption.';
        var action = 'Choose encryption';
        if (inactive) { action = 'See details'; }
        if ((encrypted && !inactive) || !outsiders(recipients).length) {
            // Not waited for: there is often no bar to remove.
            item.notificationMessages.removeAsync('notEncrypted', function () { });
            if (encrypted) { finish('encryption is on'); } else { finish('no bar needed, ' + recipients.length + ' recipients'); }
            return;
        }
        if (!inactive) { content = describeFound(findSensitive(text.join('\n'))); }
        if (inactive) { message = 'Encryption is not available: your company\'s service is not active. Ask your IT team.'; kind = 'inactive'; }
        if (!inactive && policiesOn() && window.POLICY_CHECK.ended()) { message += ' Open the panel to check it against your policies.'; kind = BAR_ENDED; }
        if (!inactive && policiesOn() && window.POLICY_CHECK.sentence()) { message = window.POLICY_CHECK.sentence(); action = 'See details'; kind = message; }
        if (content) { message = RED_DOT + 'This looks like it contains ' + content + '. Encrypt it?'; kind = message; }
        if (wasClosed(kind)) { finish('bar stays closed'); return; }
        item.notificationMessages.replaceAsync('notEncrypted', {
            type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
            message: message,
            icon: 'icon16',
            actions: [{
                actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
                actionText: action,
                commandId: 'msgComposeOpenPaneButton',
                contextData: '{}'
            }]
        }, function (result) {
            if (result.status === Office.AsyncResultStatus.Succeeded) { keepBar(kind); finish('bar shown'); } else { finish('bar ' + problem(result)); }
        });
    }

    try {
        inactive = serviceIsOff();
        if (reminderIsOff() && !inactive) { finish('reminder is off'); return; }
        item.internetHeaders.getAsync(['x-encryptmethod'], answered(function (headers) {
            var name;
            for (name in headers) { if (headers[name]) { encrypted = true; } }
        }));
        item.to.getAsync(answered(addList));
        item.cc.getAsync(answered(addList));
        item.bcc.getAsync(answered(addList));
        readText(item, addText);
    } catch (e) { finish('check failed'); }
}

// Remembers which bar is on the message, because the page that hears of its closing can be a new one.
// A policy's sentence holds a policy name and maybe a file name; it stays with this draft in Outlook.
function keepBar(kind) {
    closedBar = '';
    try { Office.context.mailbox.item.sessionData.setAsync('reminderBar', kind, function () { }); } catch (e) { /* it may come back once */ }
}

// Outlook has no event for typing, and some versions don't say when an address is typed in either. So this looks at the
// recipients and the text every three seconds for ten minutes, and again after each change of recipients.
// It runs after the event is completed, so it can't hold up the message. Where Outlook stops it, the check on Send remains.
var watching = 0;
function watchMessage() {
    'use strict';
    var item = Office.context.mailbox.item;
    var mine;
    var last = '';
    var lastPeople = null;
    var looks = 0;
    // Classic Outlook has no page to keep running. It checks on each change of recipients and on Send.
    if (typeof document === 'undefined') { return; }
    watching += 1;
    mine = watching;
    if (policiesOn()) {
        window.POLICY_CHECK.watch(item, function (people) { return !serviceIsOff() && !reminderIsOff() && outsiders(people).length > 0; },
            // Outlook stops this page about five minutes after the event. Ends before that, so the bar can still be set right.
            function () { updateReminder('policies', function () { }); }, 270000);
    }

    function look() {
        var people = [];
        var text = [];
        var waiting = 5;
        looks += 1;
        // A newer watch took over, or time is up. No answer from Outlook also ends it.
        if (mine !== watching || looks > 200) { return; }
        function answered() {
            waiting -= 1;
            // Only who gets it and what kind of thing was found. The text itself is not kept.
            if (waiting === 0) { compare(people.sort().join(' '), findSensitive(text.join('\n')).join()); }
        }
        function add(result) {
            var i;
            if (result.status !== Office.AsyncResultStatus.Succeeded) { return; }
            for (i = 0; i < result.value.length; i++) { people.push(result.value[i].emailAddress); }
            answered();
        }
        function addText(result) {
            if (result.status === Office.AsyncResultStatus.Succeeded) { text.push(result.value); }
            answered();
        }
        try {
            item.to.getAsync(add);
            item.cc.getAsync(add);
            item.bcc.getAsync(add);
            readText(item, addText);
        } catch (e) { /* the message is closed */ }
    }
    function compare(people, found) {
        var now = people + '|' + found;
        function next() { setTimeout(look, 3000); }
        if (now === last) { next(); return; }
        // Somebody else gets it now, so a closed bar may come back.
        if (lastPeople !== null && people !== lastPeople) { closedBar = ''; }
        lastPeople = people;
        last = now;
        updateReminder('watch', next);
    }
    setTimeout(look, 3000);
}

// Replies already have recipients. Starting here also loads the add-in's files early, so Send is quicker.
function onNewMessageComposeHandler(event) {
    updateReminder('new message', function () { event.completed(); watchMessage(); });
}
function onMessageRecipientsChangedHandler(event) {
    closedBar = '';
    updateReminder('recipients changed', function () { event.completed(); watchMessage(); });
}

// These three also start the time for looking again, which Outlook limits to about five minutes after an event.
function onMessageAttachmentsChangedHandler(event) {
    updateReminder('attachments changed', function () { event.completed(); watchMessage(); });
}
// Another sender can have other policies.
function onMessageFromChangedHandler(event) {
    updateReminder('sender changed', function () { event.completed(); watchMessage(); });
}
function onInfoBarDismissClickedHandler(event) {
    'use strict';
    var finished = false;
    var timer = setTimeout(function () { finish(BAR_ENDED); }, 5000);
    function finish(kind) {
        if (finished) { return; }
        finished = true;
        clearTimeout(timer);
        closedBar = kind;
        note('bar closed');
        event.completed();
        watchMessage();
    }
    try {
        Office.context.mailbox.item.sessionData.getAsync('reminderBar', function (result) {
            if (result.status === Office.AsyncResultStatus.Succeeded && result.value) { finish(result.value); } else { finish(BAR_ENDED); }
        });
    } catch (e) { finish(BAR_ENDED); }
}

// Phones only: puts the encryption chosen in the pane's phone page on every new message, and says so on the message.
function onNewPhoneMessageHandler(event) {
    'use strict';
    var finished = false;
    var headers;
    var timer = setTimeout(failed, 20000);

    function finish() {
        if (finished) { return; }
        finished = true;
        clearTimeout(timer);
        event.completed();
    }
    function say(text) {
        if (finished) { return; }
        try {
            Office.context.mailbox.item.notificationMessages.addAsync('phoneEncryption', {
                type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
                message: text,
                icon: 'none',
                persistent: false
            }, finish);
        } catch (e) { finish(); }
        setTimeout(finish, 5000);
    }
    function failed() { say('This message is NOT encrypted. The encryption add-in could not turn it on.'); }

    try {
        headers = Office.context.roamingSettings.get('phoneHeaders');
        if (!headers) { finish(); return; }
        Office.context.mailbox.item.internetHeaders.setAsync(headers, function (result) {
            if (result.status !== Office.AsyncResultStatus.Succeeded) { failed(); }
            // Still set: what is known here can be out of date, and the gateway decides.
            else if (serviceIsOff()) { say('Your company\'s encryption service is not active. This message may NOT be encrypted.'); }
            else { say('This message will be sent encrypted.'); }
        });
    } catch (e) { failed(); }
}

Office.actions.associate('onNewPhoneMessageHandler', onNewPhoneMessageHandler);
Office.actions.associate('onMessageSendHandler', onMessageSendHandler);
Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
Office.actions.associate('onMessageRecipientsChangedHandler', onMessageRecipientsChangedHandler);
Office.actions.associate('onMessageAttachmentsChangedHandler', onMessageAttachmentsChangedHandler);
Office.actions.associate('onMessageFromChangedHandler', onMessageFromChangedHandler);
Office.actions.associate('onInfoBarDismissClickedHandler', onInfoBarDismissClickedHandler);
