// Per-site settings. This is the only file that differs between brands.
window.ADDIN_CONFIG = {
    brand: 'EntrustedMail',
    // Shown in Help. Raise it with every change, together with VERSION in launchevent.js and the ?v= numbers.
    version: '3.22.0 (store)',
    // Delivery methods to offer, in order: 'portal', 'easy', 'tls'.
    methods: ['portal', 'easy', 'tls'],
    // No welcome notice: it promises encryption, and here that depends on the customer check.
    upgradeNotice: '',
    // Shown at the bottom of Help. Leave them out to hide them.
    learnMoreUrl: 'https://entrustedmail.com/',
    privacyUrl: 'https://entrustedmail.com/privacy-policy/',
    termsUrl: 'https://entrustedmail.com/our-service-agreement/',
    // Offers "Don't allow forwarding". Turn it on only once the secure portal acts on the X-Noforward header.
    noForward: true,
    // Anyone can install the store version. So the pane offers encryption only after our service has said that the person's
    // organization is an active customer. Without a lookup url (below) that never happens, and nothing can be turned on.
    requireService: true,
    // Where to ask (lookup.js). Fill in clientId, tenant, scope and url when the customer check is online.
    lookup: { clientId: '', tenant: 'organizations', scope: '', url: '' }
};
