// Asks the secure portal what this customer's admin has set: how long messages are kept, whether senders may
// choose, and the reminder. Only read here; the portal applies the rules itself, whatever the pane shows.
// The answer is kept in the mailbox (roaming settings), because launchevent.js can't wait for it on Send.
(function () {
    'use strict';

    var KEEP_MS = 30 * 24 * 60 * 60 * 1000;
    var GIVE_UP_MS = 15000;

    function days(value) {
        var n = parseInt(value, 10);
        return n >= 1 && n <= 365 ? n : null;
    }
    function oneOf(value, allowed) { return allowed.indexOf(value) < 0 ? null : value; }

    // Only the methods this add-in knows. An empty list counts as not set: then the pane offers all of them.
    function methodList(value) {
        var list = Array.isArray(value) ? ['portal', 'easy', 'tls'].filter(function (key) { return value.indexOf(key) >= 0; }) : [];
        return list.length ? list : null;
    }

    // null means "not set", and then everything works as it does without this lookup.
    function clean(answer) {
        return {
            period: days(answer.storemessage),
            sender: oneOf(answer.storemessagesender, ['on', 'off']),
            min: days(answer.storemessagemin),
            prompt: oneOf(answer.addinsendprompt, ['user', 'on', 'off']),
            // 'off' means nobody can forward this customer's portal messages.
            forward: oneOf(answer.forward, ['on', 'off']),
            // 'off' means this customer's service is suspended or cancelled.
            service: oneOf(answer.service, ['on', 'off']),
            // What this person's policies allow, and the method their company recommends. The gateway has the last word.
            methods: methodList(answer.methods),
            method: oneOf(answer.defaultmethod, methodList(answer.methods) || ['portal', 'easy', 'tls'])
        };
    }

    function loadScript(src, done) {
        var s = document.createElement('script');
        s.src = src;
        s.onload = function () { done(true); };
        s.onerror = function () { done(false); };
        document.body.appendChild(s);
    }

    // done(token), or done() if Outlook can't give one without asking the person. The pane never asks.
    var app = null;
    var asking = [];
    // Several can ask at once: Outlook is asked once, and all get the same answer. No answer in time counts as none.
    function getToken(lookup, done) {
        var timer;
        function answer(token) {
            var all = asking;
            clearTimeout(timer);
            asking = [];
            while (all.length) { all.shift()(token); }
        }
        asking.push(done);
        if (asking.length > 1) { return; }
        timer = setTimeout(answer, GIVE_UP_MS);
        try { askToken(lookup, answer); } catch (e) { answer(); }
    }
    function askToken(lookup, done) {
        function silently() {
            app.acquireTokenSilent({ scopes: [lookup.scope] }).then(function (result) { done(result.accessToken); }, function () { done(); });
        }
        if (!Office.context.requirements.isSetSupported('NestedAppAuth', '1.1')) { done(); return; }
        if (app) { silently(); return; }
        loadScript('lib/msal-browser-5.32.0.min.js', function (ok) {
            if (!ok || !window.msal) { done(); return; }
            window.msal.createNestablePublicClientApplication({
                auth: { clientId: lookup.clientId, authority: 'https://login.microsoftonline.com/' + lookup.tenant },
                cache: { cacheLocation: 'localStorage' }
            }).then(function (made) { app = made; silently(); }, function () { done(); });
        });
    }

    function ask(lookup, token, done) {
        var request = new XMLHttpRequest();
        request.onload = function () {
            var answer = null;
            try {
                // A failed lookup also comes back as 200, with ok: false, and must not replace the last good answer.
                var reply = request.status === 200 ? JSON.parse(request.responseText) : {};
                if (reply.ok === true) { answer = clean(reply.settings); }
            } catch (e) { /* not an answer */ }
            done(answer);
        };
        request.onerror = function () { done(null); };
        request.open('GET', lookup.url);
        request.setRequestHeader('Authorization', 'Bearer ' + token);
        request.send();
    }

    window.ADMIN_SETTINGS = {
        getToken: getToken,
        // The last answer, or null.
        kept: function () {
            var settings = Office.context.roamingSettings;
            var kept = settings && settings.get('adminSettings');
            return kept && new Date().getTime() - kept.at < KEEP_MS ? kept : null;
        },
        // Calls done(settings) once if the portal answers, and never if it doesn't.
        refresh: function (lookup, done) {
            var settings = Office.context.roamingSettings;
            var finished = false;
            var timer;
            if (!lookup || !lookup.url || !settings) { return; }
            function finish(answer) {
                if (finished) { return; }
                finished = true;
                clearTimeout(timer);
                if (!answer) { return; }
                answer.at = new Date().getTime();
                settings.set('adminSettings', answer);
                settings.saveAsync(function () { });
                done(answer);
            }
            timer = setTimeout(function () { finish(null); }, GIVE_UP_MS);
            try {
                getToken(lookup, function (token) {
                    if (!token || finished) { finish(null); return; }
                    ask(lookup, token, finish);
                });
            } catch (e) { finish(null); }
        }
    };
}());
