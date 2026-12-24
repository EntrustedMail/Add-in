# EntrustedMail Outlook add-in

Served by GitHub Pages at https://add-in.entrustedmail.com. Whatever is on the published branch is live for every customer.

| File | Purpose |
|---|---|
| `EmailEncryption.xml` | Manifest that customers install. It points at `MessageRead.html`. |
| `MessageRead.html`, `pane.css`, `pane.js` | The task pane |
| `config.js` | Brand name, help link and the delivery methods on offer |
| `brands/config.encrypttitan.js` | Copy over `config.js` on the EncryptTitan site |
| `MessageRead.js`, `MessageRead.css` | Version 2 files. Browsers with the old page cached still ask for them; remove after a few weeks. |

Raise the `?v=` numbers in `MessageRead.html` whenever `pane.css`, `pane.js` or `config.js` change.

The header names and values in `pane.js` are read by the mail gateways. Change them only together with the gateways.
