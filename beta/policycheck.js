// Asks our own servers which of the customer's policies this message matches, while it is being written.
// Used by the pane (MessageRead.html) and by the bar (launchevent.html). Written in ES5.
// Classic Outlook loads only launchevent.js, without a page, so there only the open pane asks.
// It never holds up Send. No answer, or an answer that can't be trusted, means that nothing is shown:
// the mail gateway checks every message after Send, whatever is shown here.
(function () {
    'use strict';

    var HIDDEN_MS = 60000;
    var LOOK_MS = 3000;
    // Kept again at least this often, so that the question on Send can tell an old answer from a live one.
    var KEEP_MS = 60000;
    var GIVE_UP_MS = 20000;
    var FILE_GIVE_UP_MS = 90000;
    // After a failed try, so a server in trouble isn't asked every few seconds.
    var REST_MS = 30000;
    var MAX_TEXT = 300000;
    var MAX_FILE = 10 * 1024 * 1024;
    // Logos in signatures are not worth sending.
    var SMALL_PICTURE = 20 * 1024;
    var ACTIONS = ['portal', 'easy', 'tls', 'quarantine'];

    var url = '';
    var only = '';
    var stopped = false;
    var waitUntil = 0;
    var token = '';
    // Outlook can be slow with the first sign-in, so one failure isn't the end.
    var TOKEN_TRIES = 3;
    var tokenFailures = 0;
    var noted = '';
    var run = 0;
    // Answers for files, by attachment id. Each file is sent once. Kept in memory only.
    var files = {};
    var textAnswer = null;
    var state = nothing();
    var keptAt = 0;
    // True when the bar's time for looking is over, so nobody takes its silence for an answer.
    var ended = false;

    function nothing() { return { action: '', matches: [], checking: false, print: '' }; }

    // Tells whether two texts are the same without keeping the text.
    function hash(text) {
        var h = 5381, i;
        for (i = 0; i < text.length; i++) { h = ((h * 33) ^ text.charCodeAt(i)) >>> 0; }
        return text.length + '.' + h;
    }
    function fingerprint(sender, subject, text, list) {
        var ids = [], i;
        for (i = 0; i < list.length; i++) { ids.push(list[i].id); }
        return hash(sender + '\n' + subject + '\n' + text) + '|' + hash(ids.sort().join(' '));
    }

    function clean(reply) {
        var out = { action: '', matches: [] }, i, m;
        if (!reply || reply.v !== 1 || reply.status !== 'ok' || ACTIONS.indexOf(reply.action) < 0 || !reply.matches) { return out; }
        for (i = 0; i < reply.matches.length; i++) {
            m = reply.matches[i];
            if (m && typeof m.policy === 'string' && m.policy) { out.matches.push({ policy: m.policy.substring(0, 60), file: m.where === 'file' }); }
        }
        // Some companies encrypt everything that goes outside. Then no policy has to match.
        if (reply.all === true) { out.all = true; }
        if (out.matches.length || out.all) { out.action = reply.action; }
        return out;
    }

    // For the diagnostics report in Help. No policy names, addresses or message content. The same thing is noted once.
    function note(text) {
        var list;
        if (text === noted) { return; }
        noted = text;
        try {
            list = JSON.parse(localStorage.getItem('emActivity') || '[]');
            list.push(new Date().toISOString().substring(0, 19) + 'Z ' + window.ADDIN_CONFIG.version + ' policies: ' + text);
            localStorage.setItem('emActivity', JSON.stringify(list.slice(-30)));
        } catch (e) { /* no storage */ }
    }

    function resting() { return new Date().getTime() < waitUntil; }

    // done(reply), or done(null) when there is no usable answer.
    function send(body, giveUp, done) {
        function post(again) {
            var request = new XMLHttpRequest();
            var finished = false;
            function finish(reply) {
                if (finished) { return; }
                finished = true;
                if (!reply) { waitUntil = Math.max(waitUntil, new Date().getTime() + REST_MS); }
                done(reply);
            }
            request.onload = function () {
                var reply = null;
                note('server answered ' + request.status);
                if (request.status === 401 && again) { finished = true; token = ''; withToken(false); return; }
                // Not allowed, or not there: asking again won't help.
                if (request.status === 401 || request.status === 403 || request.status === 404) { stopped = true; }
                if (request.status === 429) { waitUntil = new Date().getTime() + (Number(request.getResponseHeader('Retry-After')) || 60) * 1000; }
                try { if (request.status === 200) { reply = JSON.parse(request.responseText); } } catch (e) { /* not an answer */ }
                if (reply && reply.status === 'off') { stopped = true; }
                finish(reply);
            };
            request.onerror = request.ontimeout = function () { note('no answer from the server'); finish(null); };
            request.open('POST', url);
            request.timeout = giveUp;
            request.setRequestHeader('Authorization', 'Bearer ' + token);
            request.setRequestHeader('Content-Type', 'application/json');
            request.send(JSON.stringify(body));
        }
        function withToken(again) {
            if (token) { post(again); return; }
            window.ADMIN_SETTINGS.getToken(window.ADDIN_CONFIG.lookup, function (value) {
                // Outlook can't say who this is without asking the person. We never ask.
                if (!value) {
                    note('no sign-in from Outlook');
                    tokenFailures += 1;
                    if (tokenFailures >= TOKEN_TRIES) { stopped = true; }
                    waitUntil = new Date().getTime() + REST_MS;
                    done(null);
                    return;
                }
                note('signed in');
                tokenFailures = 0;
                token = value;
                post(again);
            });
        }
        if (stopped || resting()) { done(null); return; }
        try { withToken(true); } catch (e) { done(null); }
    }

    // Never ends in half an emoji: the server refuses such text.
    function cut(text) { return text.substring(0, MAX_TEXT).replace(/[\uD800-\uDBFF]$/, ''); }

    // Reads everything, or calls done(null) if Outlook can't say. done({ sender, people, subject, text, files })
    function read(item, done) {
        var got = { sender: '', people: [], subject: '', text: '', files: [], encrypted: false };
        var waiting = 8;
        var finished = false;
        function take(step) {
            return function (result) {
                if (finished) { return; }
                if (result.status !== Office.AsyncResultStatus.Succeeded) { finished = true; done(null); return; }
                step(result.value);
                waiting -= 1;
                if (waiting === 0) { finished = true; done(got); }
            };
        }
        function people(list) { got.people = got.people.concat(list); }
        item.internetHeaders.getAsync(['x-encryptmethod'], take(function (v) { var n; for (n in v) { if (v[n]) { got.encrypted = true; } } }));
        item.from.getAsync(take(function (v) { got.sender = v.emailAddress; }));
        item.to.getAsync(take(people));
        item.cc.getAsync(take(people));
        item.bcc.getAsync(take(people));
        item.subject.getAsync(take(function (v) { got.subject = v || ''; }));
        item.body.getAsync('text', take(function (v) { got.text = v || ''; }));
        item.getAttachmentsAsync(take(function (v) { got.files = v || []; }));
    }

    function wantFile(file) {
        // A cloud file is only a link, so there is nothing to read.
        return file.attachmentType !== 'cloud' && file.size <= MAX_FILE && !(file.isInline && file.size < SMALL_PICTURE);
    }

    // isOutside(people): true when somebody outside the company gets the message. changed(): the state is different.
    // lastsMs: how long this page may keep looking, or 0 for as long as it is open. At the end nothing is promised any more.
    function watch(item, isOutside, changed, lastsMs) {
        var mine, started = new Date().getTime(), lookedAt = 0, before = '', sendingText = false, checked = false;
        ended = false;
        if (!url || stopped) { return; }
        run += 1;
        mine = run;

        function current() { return mine === run && !stopped; }
        // In a hidden or slow window the browser may wake this page only once a minute. Then the last look in time is the
        // one to end on: a later one can come after Outlook has closed the page, and the bar would never say that it ended.
        function isLastLook() {
            var now = new Date().getTime(), gap = lookedAt ? now - lookedAt : 0;
            lookedAt = now;
            if (typeof document !== 'undefined' && document.hidden) { gap = Math.max(gap, HIDDEN_MS); }
            return now - started + gap > lastsMs;
        }
        function look() {
            if (mine !== run) { return; }
            if (stopped || (lastsMs && isLastLook())) {
                note(stopped ? 'check is off' : 'watch ended');
                ended = !stopped && checked;
                show(nothing());
                if (ended) { changed(); }
                return;
            }
            try {
                read(item, function (now) {
                    if (mine !== run) { return; }
                    try { if (now) { compare(now); } } catch (e) { /* nothing is shown */ }
                    setTimeout(look, LOOK_MS);
                });
            } catch (e) { /* the message is closed */ }
        }

        function compare(now) {
            var print = fingerprint(now.sender, now.subject, now.text, now.files);
            var textPrint = hash(now.sender + '\n' + now.subject + '\n' + now.text);
            var paused = textPrint === before;
            before = textPrint;
            checked = false;
            // Nothing leaves Outlook for a message that stays inside the company, or that is already set to be encrypted.
            if (now.encrypted || !isOutside(now.people)) { show(nothing()); return; }
            // While we test: only messages whose subject starts with these words are sent to be checked.
            if (only && now.subject.toUpperCase().indexOf(only) !== 0) { show(nothing()); return; }
            checked = true;
            // Another sender can have other policies.
            if (files.sender !== now.sender) { files = { sender: now.sender }; textAnswer = null; }
            if (paused && !sendingText && !resting() && (!textAnswer || textAnswer.print !== textPrint)) { checkText(now, textPrint); }
            checkFiles(now);
            combine(now, print, textPrint);
        }

        function checkText(now, textPrint) {
            if (!(now.subject + now.text).replace(/\s+/g, '')) { return; }
            sendingText = true;
            send({ v: 1, sender: now.sender, subject: now.subject, text: cut(now.text), files: [] }, GIVE_UP_MS, function (reply) {
                sendingText = false;
                // No answer: try again on a later look.
                if (!current() || !reply) { return; }
                textAnswer = clean(reply);
                textAnswer.print = textPrint;
            });
        }

        // One file at a time, so a big one can't crowd out the rest of Outlook's traffic.
        function checkFiles(now) {
            var answers = files, i, file;
            if (answers.busy || resting()) { return; }
            for (i = 0; i < now.files.length; i++) {
                file = now.files[i];
                if (!answers['f' + file.id] && wantFile(file)) { sendFile(now.sender, file, answers); return; }
            }
        }
        function sendFile(sender, file, answers) {
            var tries = (answers['t' + file.id] || 0) + 1;
            answers['t' + file.id] = tries;
            answers.busy = true;
            function finish(answer) {
                answers.busy = false;
                // Two tries, and then it counts as not checked: nothing is said about it.
                if (answer || tries >= 2) { answers['f' + file.id] = answer || { action: '', matches: [] }; }
            }
            item.getAttachmentContentAsync(file.id, function (result) {
                if (result.status !== Office.AsyncResultStatus.Succeeded || result.value.format !== 'base64') { finish(null); return; }
                send({ v: 1, sender: sender, subject: '', text: '', files: [{ id: String(file.id), name: file.name, content: result.value.content }] },
                    FILE_GIVE_UP_MS, function (reply) {
                        var answer = reply && reply.status === 'ok' ? clean(reply) : null, i;
                        if (answer) { for (i = 0; i < answer.matches.length; i++) { answer.matches[i].name = file.name; } }
                        finish(answer);
                    });
            });
        }

        // An older answer about the text is not shown for newer text.
        function combine(now, print, textPrint) {
            var next = nothing(), i, answer, file;
            next.print = print;
            function add(a) {
                // Held for review wins: then the message is not simply sent encrypted. Its policy is the one to name.
                if (a.action === 'quarantine' && next.action !== 'quarantine') { next.matches = a.matches.concat(next.matches); next.action = a.action; return; }
                next.matches = next.matches.concat(a.matches);
                if (a.action && !next.action) { next.action = a.action; }
            }
            if (textAnswer && textAnswer.print === textPrint) { add(textAnswer); }
            for (i = 0; i < now.files.length; i++) {
                file = now.files[i];
                answer = files['f' + file.id];
                if (answer) { add(answer); } else if (wantFile(file)) { next.checking = true; }
            }
            show(next);
        }

        function show(next) {
            var old = state;
            state = next;
            // A page that knows nothing yet leaves the other page's answer alone.
            if (next.action ? old.print !== next.print || old.action !== next.action || new Date().getTime() - keptAt > KEEP_MS : keptAt) { keep(next); }
            if (sentence(old) !== sentence(next) || old.checking !== next.checking) { changed(); }
        }
        // For the question on Send, which can run on another page. Only a fingerprint and the action, for this message only.
        function keep(s) {
            keptAt = s.action ? new Date().getTime() : 0;
            try { item.sessionData.setAsync('policyCheck', JSON.stringify({ print: s.print, action: s.action, at: keptAt }), function () { }); } catch (e) { /* the question is asked as usual */ }
        }
        note(lastsMs ? 'watch started (bar)' : 'watch started (panel)');
        look();
    }

    // One sentence of at most 150 characters, which is all Outlook's bar allows. '' when nothing matches.
    function sentence(s) {
        var end, name, m, text;
        if (!s.action) { return ''; }
        m = s.matches[0];
        if (!m) { return 'This message will be ' + (s.action === 'quarantine' ? 'held for review' : 'encrypted') + '. Your company does this for all mail to outside addresses.'; }
        end = s.action === 'quarantine' ? 'This message will be held for review because ' : 'This message will be encrypted because ';
        name = m.file && m.name ? m.name : 'it';
        text = end + name + ' matches your ' + m.policy + ' policy.';
        if (text.length > 145) { text = end + (m.file ? 'an attachment' : 'it') + ' matches your ' + m.policy + ' policy.'; }
        return text.substring(0, 145);
    }

    url = (window.ADDIN_CONFIG && window.ADDIN_CONFIG.draftCheck && window.ADDIN_CONFIG.draftCheck.url) || '';
    only = String((window.ADDIN_CONFIG && window.ADDIN_CONFIG.draftCheck && window.ADDIN_CONFIG.draftCheck.onlySubject) || '').toUpperCase();

    window.POLICY_CHECK = {
        // Off without an address. Then nothing is asked and nothing about the content is shown.
        on: function () { return !!url; },
        watch: watch,
        sentence: function () { return sentence(state); },
        action: function () { return state.action; },
        checking: function () { return state.checking; },
        ended: function () { return ended; },
        fingerprint: fingerprint
    };
}());
