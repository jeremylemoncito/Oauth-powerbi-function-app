const { app } = require('@azure/functions');
const axios = require("axios");

//secrets initialization
const clientId =  ""
const tenantId= ""
const secret= ""

const config = {
  clientId: clientId,
  clientSecret: secret,
  tenantId: tenantId,
  scope: "https://analysis.windows.net/powerbi/api/.default",
};

let tokenCache = {
  accessToken: null,
  expiresAt: 0,
};

async function getAccessToken() {

  console.log("Getting access token...");

  if (tokenCache.accessToken && Date.now() < tokenCache.expiresAt - 120000) {
    console.log(tokenCache.accessToken)
    return tokenCache.accessToken;
  }

  const url = `https://login.microsoftonline.com/${config.tenantId}/oauth2/v2.0/token`;

  const params = new URLSearchParams({
    grant_type: "client_credentials",
    client_id: config.clientId,
    client_secret: config.clientSecret,
    scope: config.scope,
  });

  try {
    const { data } = await axios.post(url, params, {
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
    });

    // Cache token
    tokenCache = {
      accessToken: data.access_token,
      expiresAt: Date.now() + data.expires_in * 1000,
    };

    console.log("Access token acquired successfully");
    return tokenCache.accessToken;

  } catch (err) {
    const errData = err.response?.data;
    console.error("Failed to acquire token:", errData || err.message);
    throw new Error(
      `Authentication failed: ${errData?.error_description || err.message}`
    );
  }
}

async function getEmbedUrl(access_token){
    const workspaceId = '';
    const reportId = '';

    const report = await axios.get(
    `https://api.powerbi.com/v1.0/myorg/groups/${workspaceId}/reports/${reportId}`,
    { headers: { Authorization: `Bearer ${access_token}` } }
    );

    const embedUrl = report.data.embedUrl;
    return embedUrl;
}

async function main(){
    const access_token = await getAccessToken();
    const embed_url = await getEmbedUrl(access_token);
    return {accessToken: access_token, embedUrl:embed_url}
}

app.http('httpTrigger1', {
    methods: ['GET', 'POST'],
    authLevel: 'anonymous',
    handler: async (request, context) => {
        context.log(`Http function processed request for url "${request.url}"`);
        const name = request.query.get('name') || await request.text() || 'world';
        const { accessToken, embedUrl } = await main();
        return { 
            jsonBody: {accessToken: accessToken, embedUrl: embedUrl} 
        };
    }
});