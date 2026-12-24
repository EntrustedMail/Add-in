// Runs when the person presses Send. Asks once if the message goes outside the company with no encryption set.
// Written in ES5, in one file, with no page: classic Outlook runs it without a browser.
// No "a ? b : c" either: older classic Outlook then refuses to load the file.
// If something can't be checked in time, it asks instead of sending quietly. The person can always choose Send Anyway.
function onMessageSendHandler(event) {
    'use strict';
    var item = Office.context.mailbox.item;
    var finished = false;
    var recipients = [];
    var waiting = 4;
    var listsRead = 0;
    var headersRead = false;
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
    }

    function decide() {
        var found;
        if (finished) { return; }
        try {
            found = outsiders(recipients);
            if (found.length) { ask(found); } else if (listsRead === 3) { allow(); } else { askUnknown(); }
        } catch (e) { askUnknown(); }
    }

    function ask(found) {
        var shown = found.slice(0, 2).join(', ').substring(0, 200);
        var more = '';
        if (found.length > 2) { more = ' and ' + (found.length - 2) + ' more'; }
        if (headersRead) { stop('It is going outside your company without encryption, to ' + shown + more + '.'); }
        else { stop('It is going outside your company to ' + shown + more + ', and we could not check in time whether encryption is on.'); }
    }
    function askUnknown() {
        stop('We could not check in time whether it is going outside your company without encryption.');
    }
    function stop(reason) {
        finish({
            allowEvent: false,
            errorMessage: 'Your message has not been sent yet. ' + reason +
                ' To protect it, click "Choose encryption", pick a method, then send it.',
            cancelLabel: 'Choose encryption',
            commandId: 'msgComposeOpenPaneButton',
            // Tells the pane why it was opened, so it can say what to do next.
            contextData: '{"fromSend":true}'
        });
    }

    try {
        if (reminderIsOff()) { allow(); return; }
        // Asked all at once, because each question to Outlook takes time. Decides when all four have answered.
        item.internetHeaders.getAsync(['x-encryptmethod'], answered(function (headers) {
            var name;
            headersRead = true;
            for (name in headers) { if (headers[name]) { allow(); return; } }
        }));
        item.to.getAsync(answered(addList));
        item.cc.getAsync(answered(addList));
        item.bcc.getAsync(answered(addList));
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

// Notes what the add-in did on this computer, for the diagnostics report in Help. No addresses and no message content.
// Classic Outlook on Windows has no storage here, and then nothing is noted.
var VERSION = '3.14.1';
function note(text) {
    var list;
    try {
        list = JSON.parse(localStorage.getItem('emActivity') || '[]');
        list.push(new Date().toISOString().substring(0, 19) + 'Z ' + VERSION + ' ' + text);
        localStorage.setItem('emActivity', JSON.stringify(list.slice(-12)));
    } catch (e) { /* no storage */ }
}
function problem(result) {
    if (result && result.error) { return 'failed (' + (result.error.code || result.error.name) + ')'; }
    return 'failed';
}

// While the message is being written: shows a bar on it when it goes outside the company without encryption.
// Only a reminder. If anything can't be checked it leaves the bar as it is, because onMessageSendHandler still asks.
// why: what made it look, for the notes. Calls done() once.
function updateReminder(why, done) {
    'use strict';
    var item = Office.context.mailbox.item;
    var finished = false;
    var recipients = [];
    var encrypted = false;
    var waiting = 4;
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

    function show() {
        if (encrypted || !outsiders(recipients).length) {
            // Not waited for: there is often no bar to remove.
            item.notificationMessages.removeAsync('notEncrypted', function () { });
            if (encrypted) { finish('encryption is on'); } else { finish('no bar needed, ' + recipients.length + ' recipients'); }
            return;
        }
        item.notificationMessages.replaceAsync('notEncrypted', {
            type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
            message: 'This message is going outside your company without encryption.',
            icon: 'icon16',
            actions: [{
                actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
                actionText: 'Choose encryption',
                commandId: 'msgComposeOpenPaneButton',
                contextData: '{}'
            }]
        }, function (result) {
            if (result.status === Office.AsyncResultStatus.Succeeded) { finish('bar shown'); } else { finish('bar ' + problem(result)); }
        });
    }

    try {
        if (reminderIsOff()) { finish('reminder is off'); return; }
        item.internetHeaders.getAsync(['x-encryptmethod'], answered(function (headers) {
            var name;
            for (name in headers) { if (headers[name]) { encrypted = true; } }
        }));
        item.to.getAsync(answered(addList));
        item.cc.getAsync(answered(addList));
        item.bcc.getAsync(answered(addList));
    } catch (e) { finish('check failed'); }
}

// Some Outlook versions don't say when an address is typed in, so this looks every two seconds for ten minutes.
// It runs after the event is completed, so it can't hold up the message. Where Outlook stops it, nothing is lost.
var watching = 0;
function watchRecipients() {
    'use strict';
    var item = Office.context.mailbox.item;
    var mine;
    var last = '';
    var looks = 0;
    // Classic Outlook has no page to keep running, and tells us about every change itself.
    if (typeof document === 'undefined') { return; }
    watching += 1;
    mine = watching;

    function look() {
        var found = [];
        var waiting = 3;
        looks += 1;
        // A newer message took over, or time is up. No answer from Outlook also ends it.
        if (mine !== watching || looks > 300) { return; }
        function add(result) {
            var i;
            if (result.status !== Office.AsyncResultStatus.Succeeded) { return; }
            for (i = 0; i < result.value.length; i++) { found.push(result.value[i].emailAddress); }
            waiting -= 1;
            if (waiting === 0) { compare(found.sort().join(' ')); }
        }
        try {
            item.to.getAsync(add);
            item.cc.getAsync(add);
            item.bcc.getAsync(add);
        } catch (e) { /* the message is closed */ }
    }
    function compare(now) {
        function next() { setTimeout(look, 2000); }
        if (now === last) { next(); return; }
        last = now;
        updateReminder('watch', next);
    }
    setTimeout(look, 2000);
}

// Replies already have recipients. Starting here also loads the add-in's files early, so Send is quicker.
function onNewMessageComposeHandler(event) {
    updateReminder('new message', function () { event.completed(); watchRecipients(); });
}
function onMessageRecipientsChangedHandler(event) {
    updateReminder('recipients changed', function () { event.completed(); });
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
            if (result.status === Office.AsyncResultStatus.Succeeded) { say('This message will be sent encrypted.'); }
            else { failed(); }
        });
    } catch (e) { failed(); }
}

Office.actions.associate('onNewPhoneMessageHandler', onNewPhoneMessageHandler);
Office.actions.associate('onMessageSendHandler', onMessageSendHandler);
Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
Office.actions.associate('onMessageRecipientsChangedHandler', onMessageRecipientsChangedHandler);
