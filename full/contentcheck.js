// What the text of a message contains. Used by the pane; launchevent.js has the same rules, because classic Outlook loads
// only that one file. Change both together.
// The same rules as our mail gateway at its "Standard" level, for Social Security and card numbers. Nothing leaves
// Outlook, and what is found is never stored. Finding nothing does not mean that the message is safe.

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
// launchevent.js.
var FIXED_RULES = false;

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
