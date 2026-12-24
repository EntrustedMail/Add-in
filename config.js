// Per-site settings. This is the only file that differs between brands.
window.ADDIN_CONFIG = {
    brand: 'EntrustedMail',
    // Shown in Help. Raise it with every change, together with the ?v= numbers in MessageRead.html.
    version: '3.14.0',
    // Where "Send diagnostics" in Help goes.
    supportEmail: 'caredesk@entrustedmail.com',
    // Delivery methods to offer, in order: 'portal', 'easy', 'tls'.
    methods: ['portal', 'easy', 'tls'],
    // Shows the welcome notice once per person. Change the value to show it again, or use '' for no notice.
    upgradeNotice: '3.3',
    // Shown at the bottom of Help. Leave them out to hide both links.
    privacyUrl: 'https://entrustedmail.com/privacy-policy/',
    termsUrl: 'https://entrustedmail.com/our-service-agreement/'
};
