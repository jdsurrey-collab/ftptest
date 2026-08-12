const { ClientSecretCredential } = require('@azure/identity');
const { Client } = require('@microsoft/microsoft-graph-client');
const { TokenCredentialAuthenticationProvider } = require('@microsoft/microsoft-graph-client/authProviders/azureTokenCredentials');

module.exports = async function (context, req) {
    if (req.method !== 'POST') {
        context.res = { status: 405, body: { message: 'Method not allowed' } };
        return;
    }

    const { filename, contentType, data, name, orderNumber, email } = req.body || {};

    if (!filename || !data || !orderNumber) {
        context.res = { status: 400, body: { message: 'Missing required fields' } };
        return;
    }

    try {
        const credential = new ClientSecretCredential(
            process.env.TENANT_ID,
            process.env.CLIENT_ID,
            process.env.CLIENT_SECRET
        );

        const authProvider = new TokenCredentialAuthenticationProvider(credential, {
            scopes: ['https://graph.microsoft.com/.default']
        });

        const client = Client.initWithMiddleware({ authProvider });

        const fileBuffer = Buffer.from(data, 'base64');

        const timestamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
        const safeFilename = `${orderNumber}_${timestamp}_${filename.replace(/[^a-zA-Z0-9._-]/g, '_')}`;
        const uploadPath = `Uploads/${safeFilename}`;

        await client
            .api(`/sites/${process.env.SHAREPOINT_SITE_ID}/drives/${process.env.SHAREPOINT_DRIVE_ID}/root:/${uploadPath}:/content`)
            .headers({ 'Content-Type': contentType || 'application/octet-stream' })
            .put(fileBuffer);

        const metadata = [
            `Order Number: ${orderNumber}`,
            `Submitted By: ${name}`,
            `Email: ${email}`,
            `File: ${filename}`,
            `Submitted At: ${new Date().toUTCString()}`
        ].join('\n');

        await client
            .api(`/sites/${process.env.SHAREPOINT_SITE_ID}/drives/${process.env.SHAREPOINT_DRIVE_ID}/root:/Uploads/${orderNumber}_${timestamp}_metadata.txt:/content`)
            .headers({ 'Content-Type': 'text/plain' })
            .put(Buffer.from(metadata, 'utf8'));

        context.res = {
            status: 200,
            body: { message: 'File uploaded successfully' }
        };

    } catch (err) {
        context.log.error('Upload error:', err.message);
        context.res = {
            status: 500,
            body: { message: 'Upload failed. Please try again.' }
        };
    }
};
