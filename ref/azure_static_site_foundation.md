# 365 Evergreen - Azure Static Web App Foundation

## Project Structure

```
365-evergreen-site/
├── src/
│   ├── components/
│   │   ├── Header.js
│   │   ├── Footer.js
│   │   ├── BlogCard.js
│   │   └── ContactForm.js
│   ├── pages/
│   │   ├── index.html
│   │   ├── services.html
│   │   ├── blog.html
│   │   └── contact.html
│   ├── styles/
│   │   ├── main.css
│   │   └── components.css
│   ├── js/
│   │   ├── app.js
│   │   ├── api-client.js
│   │   └── auth.js
│   └── assets/
│       └── images/
├── api/
│   ├── dataverse/
│   │   ├── contacts/
│   │   │   ├── get.js
│   │   │   └── post.js
│   │   └── leads/
│   │       ├── get.js
│   │       └── post.js
│   ├── sharepoint/
│   │   ├── documents/
│   │   │   └── get.js
│   │   └── lists/
│   │       ├── get.js
│   │       └── post.js
│   ├── wordpress/
│   │   └── posts/
│   │       └── get.js
│   └── shared/
│       ├── auth.js
│       └── utils.js
├── .github/
│   └── workflows/
│       └── azure-static-web-apps.yml
├── staticwebapp.config.json
├── package.json
└── README.md
```

## Core Configuration Files

### 1. staticwebapp.config.json
```json
{
  "routes": [
    {
      "route": "/api/*",
      "allowedRoles": ["authenticated"]
    },
    {
      "route": "/admin/*",
      "allowedRoles": ["administrator"]
    }
  ],
  "navigationFallback": {
    "rewrite": "/index.html",
    "exclude": ["/api/*", "*.{css,scss,js,png,gif,ico,jpg,svg}"]
  },
  "responseOverrides": {
    "401": {
      "statusCode": 302,
      "redirect": "/.auth/login/aad"
    }
  },
  "auth": {
    "identityProviders": {
      "azureActiveDirectory": {
        "userDetailsClaim": "http://schemas.xmlsoap.org/ws/2005/05/identity/claims/name",
        "registration": {
          "openIdIssuer": "https://login.microsoftonline.com/{tenant-id}/v2.0",
          "clientIdSettingName": "AAD_CLIENT_ID",
          "clientSecretSettingName": "AAD_CLIENT_SECRET"
        }
      }
    }
  }
}
```

### 2. package.json
```json
{
  "name": "365-evergreen-site",
  "version": "1.0.0",
  "description": "Microsoft 365 Consulting Company Website",
  "scripts": {
    "build": "npm run build:css && npm run build:js",
    "build:css": "postcss src/styles/main.css -o dist/css/main.css",
    "build:js": "webpack --mode production",
    "dev": "concurrently \"npm run dev:css\" \"npm run dev:js\" \"swa start\"",
    "dev:css": "postcss src/styles/main.css -o dist/css/main.css --watch",
    "dev:js": "webpack --mode development --watch",
    "swa:start": "swa start dist --api-location api"
  },
  "dependencies": {
    "@azure/msal-browser": "^3.0.0",
    "axios": "^1.6.0"
  },
  "devDependencies": {
    "@azure/static-web-apps-cli": "^1.1.0",
    "concurrently": "^8.2.0",
    "postcss": "^8.4.0",
    "postcss-cli": "^10.1.0",
    "webpack": "^5.88.0",
    "webpack-cli": "^5.1.0"
  }
}
```

## API Functions

### 3. api/dataverse/contacts/post.js
```javascript
const { Client } = require('@azure/msal-node');

module.exports = async function (context, req) {
    try {
        // Authentication with Dataverse
        const clientApp = new Client({
            auth: {
                clientId: process.env.DATAVERSE_CLIENT_ID,
                clientSecret: process.env.DATAVERSE_CLIENT_SECRET,
                authority: `https://login.microsoftonline.com/${process.env.TENANT_ID}`
            }
        });

        const clientCredentialRequest = {
            scopes: [`${process.env.DATAVERSE_URL}/.default`],
        };

        const response = await clientApp.acquireTokenByClientCredential(clientCredentialRequest);
        const accessToken = response.accessToken;

        // Create contact in Dataverse
        const contactData = {
            firstname: req.body.firstName,
            lastname: req.body.lastName,
            emailaddress1: req.body.email,
            telephone1: req.body.phone,
            description: req.body.message
        };

        const dataverseResponse = await fetch(`${process.env.DATAVERSE_URL}/api/data/v9.2/contacts`, {
            method: 'POST',
            headers: {
                'Authorization': `Bearer ${accessToken}`,
                'Content-Type': 'application/json',
                'OData-MaxVersion': '4.0',
                'OData-Version': '4.0'
            },
            body: JSON.stringify(contactData)
        });

        if (dataverseResponse.ok) {
            context.res = {
                status: 201,
                body: { message: "Contact created successfully" }
            };
        } else {
            throw new Error(`Dataverse API error: ${dataverseResponse.status}`);
        }

    } catch (error) {
        context.log.error('Error creating contact:', error);
        context.res = {
            status: 500,
            body: { error: "Failed to create contact" }
        };
    }
};
```

### 4. api/sharepoint/documents/get.js
```javascript
const { Client } = require('@microsoft/microsoft-graph-client');
const { TokenCredentialAuthenticationProvider } = require('@microsoft/microsoft-graph-client/authProviders/azureTokenCredentials');
const { ClientSecretCredential } = require('@azure/identity');

module.exports = async function (context, req) {
    try {
        const credential = new ClientSecretCredential(
            process.env.TENANT_ID,
            process.env.GRAPH_CLIENT_ID,
            process.env.GRAPH_CLIENT_SECRET
        );

        const authProvider = new TokenCredentialAuthenticationProvider(credential, {
            scopes: ['https://graph.microsoft.com/.default']
        });

        const graphClient = Client.initWithMiddleware({ authProvider });

        // Get documents from SharePoint document library
        const siteId = process.env.SHAREPOINT_SITE_ID;
        const listId = process.env.SHAREPOINT_DOCUMENTS_LIST_ID;

        const documents = await graphClient
            .sites(siteId)
            .lists(listId)
            .items
            .expand('driveItem')
            .get();

        const formattedDocs = documents.value.map(item => ({
            id: item.id,
            name: item.driveItem?.name || 'Unknown',
            size: item.driveItem?.size || 0,
            lastModified: item.driveItem?.lastModifiedDateTime,
            downloadUrl: item.driveItem?.['@microsoft.graph.downloadUrl']
        }));

        context.res = {
            status: 200,
            body: { documents: formattedDocs }
        };

    } catch (error) {
        context.log.error('Error fetching SharePoint documents:', error);
        context.res = {
            status: 500,
            body: { error: "Failed to fetch documents" }
        };
    }
};
```

### 5. api/wordpress/posts/get.js
```javascript
const axios = require('axios');

module.exports = async function (context, req) {
    try {
        const wordpressUrl = process.env.WORDPRESS_URL;
        const postsPerPage = req.query.per_page || 10;
        const page = req.query.page || 1;

        const response = await axios.get(`${wordpressUrl}/wp-json/wp/v2/posts`, {
            params: {
                per_page: postsPerPage,
                page: page,
                _embed: true // Include featured images and author info
            }
        });

        const posts = response.data.map(post => ({
            id: post.id,
            title: post.title.rendered,
            excerpt: post.excerpt.rendered,
            content: post.content.rendered,
            slug: post.slug,
            date: post.date,
            author: post._embedded?.author?.[0]?.name || 'Unknown',
            featuredImage: post._embedded?.['wp:featuredmedia']?.[0]?.source_url || null,
            categories: post._embedded?.['wp:term']?.[0]?.map(cat => cat.name) || []
        }));

        context.res = {
            status: 200,
            headers: {
                'Content-Type': 'application/json',
                'Cache-Control': 'public, max-age=300' // Cache for 5 minutes
            },
            body: { posts, totalPages: response.headers['x-wp-totalpages'] }
        };

    } catch (error) {
        context.log.error('Error fetching WordPress posts:', error);
        context.res = {
            status: 500,
            body: { error: "Failed to fetch blog posts" }
        };
    }
};
```

## Frontend JavaScript

### 6. src/js/api-client.js
```javascript
class ApiClient {
    constructor() {
        this.baseUrl = window.location.origin;
    }

    async createContact(contactData) {
        try {
            const response = await fetch(`${this.baseUrl}/api/dataverse/contacts`, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify(contactData)
            });

            if (!response.ok) {
                throw new Error(`HTTP error! status: ${response.status}`);
            }

            return await response.json();
        } catch (error) {
            console.error('Error creating contact:', error);
            throw error;
        }
    }

    async getBlogPosts(page = 1, perPage = 10) {
        try {
            const response = await fetch(`${this.baseUrl}/api/wordpress/posts?page=${page}&per_page=${perPage}`);
            
            if (!response.ok) {
                throw new Error(`HTTP error! status: ${response.status}`);
            }

            return await response.json();
        } catch (error) {
            console.error('Error fetching blog posts:', error);
            throw error;
        }
    }

    async getDocuments() {
        try {
            const response = await fetch(`${this.baseUrl}/api/sharepoint/documents`);
            
            if (!response.ok) {
                throw new Error(`HTTP error! status: ${response.status}`);
            }

            return await response.json();
        } catch (error) {
            console.error('Error fetching documents:', error);
            throw error;
        }
    }
}

window.ApiClient = new ApiClient();
```

## GitHub Actions Deployment Pipeline

### 7. .github/workflows/azure-static-web-apps.yml
```yaml
name: Azure Static Web Apps CI/CD

on:
  push:
    branches:
      - main
  pull_request:
    types: [opened, synchronize, reopened, closed]
    branches:
      - main

jobs:
  build_and_deploy_job:
    if: github.event_name == 'push' || (github.event_name == 'pull_request' && github.event.action != 'closed')
    runs-on: ubuntu-latest
    name: Build and Deploy Job
    steps:
      - uses: actions/checkout@v3
        with:
          submodules: true

      - name: Setup Node.js
        uses: actions/setup-node@v3
        with:
          node-version: '18'
          cache: 'npm'

      - name: Install dependencies
        run: npm ci

      - name: Build application
        run: npm run build

      - name: Build And Deploy
        id: builddeploy
        uses: Azure/static-web-apps-deploy@v1
        with:
          azure_static_web_apps_api_token: ${{ secrets.AZURE_STATIC_WEB_APPS_API_TOKEN }}
          repo_token: ${{ secrets.GITHUB_TOKEN }}
          action: "upload"
          app_location: "/src"
          api_location: "/api"
          output_location: "/dist"

  close_pull_request_job:
    if: github.event_name == 'pull_request' && github.event.action == 'closed'
    runs-on: ubuntu-latest
    name: Close Pull Request Job
    steps:
      - name: Close Pull Request
        id: closepullrequest
        uses: Azure/static-web-apps-deploy@v1
        with:
          azure_static_web_apps_api_token: ${{ secrets.AZURE_STATIC_WEB_APPS_API_TOKEN }}
          action: "close"
```

## Environment Variables Required

Add these to your Azure Static Web App configuration:

```
# Azure AD Authentication
AAD_CLIENT_ID=your-aad-client-id
AAD_CLIENT_SECRET=your-aad-client-secret
TENANT_ID=your-tenant-id

# Dataverse API
DATAVERSE_URL=https://yourorg.crm.dynamics.com
DATAVERSE_CLIENT_ID=your-dataverse-app-id
DATAVERSE_CLIENT_SECRET=your-dataverse-app-secret

# Microsoft Graph (SharePoint)
GRAPH_CLIENT_ID=your-graph-app-id
GRAPH_CLIENT_SECRET=your-graph-app-secret
SHAREPOINT_SITE_ID=your-sharepoint-site-id
SHAREPOINT_DOCUMENTS_LIST_ID=your-document-library-id

# WordPress
WORDPRESS_URL=https://yourblog.wordpress.com
```

## Deployment Steps

1. **Create Azure Static Web App**
   ```bash
   az staticwebapp create \
     --name 365-evergreen-site \
     --resource-group your-resource-group \
     --source https://github.com/yourusername/365-evergreen-site \
     --location "Central US" \
     --branch main \
     --app-location "/src" \
     --api-location "/api" \
     --output-location "/dist"
   ```

2. **Configure App Registrations**
   - Create Azure AD app registrations for Dataverse and Graph API access
   - Grant appropriate permissions (Dataverse: user_impersonation, Graph: Sites.Read.All, etc.)
   - Add redirect URIs for your static web app domain

3. **Set Environment Variables**
   - Configure all required environment variables in Azure Static Web App settings
   - Ensure secrets are properly secured

4. **Deploy via GitHub Actions**
   - Push code to main branch
   - GitHub Actions will automatically build and deploy
   - Monitor deployment logs for any issues

## Next Steps

1. Customize the frontend design and branding for 365 Evergreen
2. Add authentication flows for protected content
3. Implement error handling and loading states
4. Add monitoring and analytics
5. Configure custom domain and SSL certificate
6. Set up content security policies
7. Add performance optimization (CDN, image optimization)

This foundation provides a scalable, secure, and maintainable structure for your Microsoft consulting website with full integration to your required Microsoft services.