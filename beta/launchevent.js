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
    function domain(address) { return String(address || '').split('@').pop().toLowerCase(); }

    function outsiders(list) {
        var own = domain(Office.context.mailbox.userProfile.emailAddress);
        var found = [], i, r;
        for (i = 0; i < list.length; i++) {
            r = list[i];
            // 'user' and 'distributionList' are people and lists in the sender's own organization.
            if (domain(r.emailAddress) !== own && r.recipientType !== 'user' && r.recipientType !== 'distributionList') {
                found.push(r.emailAddress || r.displayName);
            }
        }
        return found;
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
        if (Office.context.roamingSettings.get('sendPrompt') === 'off') { allow(); return; }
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

// Does nothing by itself. Starting the add-in when a message is opened loads its files, so Send is quicker.
function onNewMessageComposeHandler(event) {
    event.completed();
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
