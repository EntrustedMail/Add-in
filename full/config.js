// Per-site settings. This is the only file that differs between brands.
window.ADDIN_CONFIG = {
    brand: 'EntrustedMail',
    // Shown in Help. Raise it with every change, together with VERSION in launchevent.js and the ?v= numbers.
    version: '3.18.0',
    // Delivery methods to offer, in order: 'portal', 'easy', 'tls'.
    methods: ['portal', 'easy', 'tls'],
    // Shows the welcome notice once per person. Change the value to show it again, or use '' for no notice.
    upgradeNotice: '3.3',
    // Shown at the bottom of Help. Leave them out to hide them.
    learnMoreUrl: 'https://entrustedmail.com/',
    privacyUrl: 'https://entrustedmail.com/privacy-policy/',
    termsUrl: 'https://entrustedmail.com/our-service-agreement/',
    // Offers "Don't allow forwarding". Turn it on only once the secure portal acts on the X-Noforward header.
    noForward: false
};
