// Per-site settings. This is the only file that differs between brands.
window.ADDIN_CONFIG = {
    brand: 'EntrustedMail',
    // Shown in Help. Raise it with every change, together with VERSION in launchevent.js and the ?v= numbers.
    version: '3.21.0 (beta)',
    // Delivery methods to offer, in order: 'portal', 'easy', 'tls'.
    methods: ['portal', 'easy', 'tls'],
    // Shows the welcome notice once per person. Change the value to show it again, or use '' for no notice.
    upgradeNotice: '3.3',
    // Shown at the bottom of Help. Leave them out to hide them.
    learnMoreUrl: 'https://entrustedmail.com/',
    privacyUrl: 'https://entrustedmail.com/privacy-policy/',
    termsUrl: 'https://entrustedmail.com/our-service-agreement/',
    // Page where senders see which of their encrypted messages were read. Opens in the browser. Leave it out to hide the link.
    // Test site only for now. Never add the sender's address to it: the page asks for it.
    myMessagesUrl: 'https://access2.stage1.encrypt01.com/my-messages',
    // Offers "Don't allow forwarding". Turn it on only once the secure portal acts on the X-Noforward header.
    noForward: true,
    // Where to read what the customer's admin set in the portal (lookup.js). Without a url nothing is looked up.
    lookup: {
        clientId: '8afc3d4f-1ba0-4a6c-a343-80f06dacfe47',
        tenant: '9b18bc28-0df7-4445-91f8-1f83d39e61fe',
        scope: 'api://8afc3d4f-1ba0-4a6c-a343-80f06dacfe47/Settings.Read',
        url: ''
    },
    // Where to ask which of the customer's policies a message matches (policycheck.js). Without a url nothing is sent, and
    // none of the content warnings are shown (the fixed rules are off, see FIXED_RULES).
    // onlySubject: while we test against the test portal, only messages whose subject starts with these words are sent there.
    draftCheck: { url: 'https://access2-api.stage1.encrypt01.com/api/addin/draft-check', onlySubject: 'POLICY TEST' }
};
