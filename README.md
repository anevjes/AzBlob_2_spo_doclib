# Blob to SharePoint Uploader (Azure Durable Functions)

This project contains an Azure Durable Function that triggers when a file is uploaded to an Azure Blob Storage container (`input-files`) and uploads it to a SharePoint Online Document Library (OneDrive, Team Site, or Group).

**Features:**
*   **Large File Support**: Automatically switches between direct upload (files < 4MB) and **Microsoft Graph Upload Session** (chunked upload) for large files (tested > 500MB).
*   **Managed Identity Support**: Can connect to Azure Storage using System-Assigned Managed Identity (`DefaultAzureCredential`) or standard Connection Strings.
*   **SharePoint Flexibility**: Uploads to any document library via `Drive ID`.

## Prerequisites

1.  **Azure Function App** (Python 3.10+ recommended)
2.  **Azure Storage Account** (Trigger & State storage)
3.  **Microsoft Entra ID (Azure AD) App Registration**:
    *   **Permissions**: `Sites.ReadWrite.All` (Application Permission).
        *   *Note*: Since the app performs Site Searches and Drive enumerations, `Sites.ReadWrite.All` is recommended. `Files.ReadWrite.All` may be insufficient for site lookup.
    *   **Consent**: Required. You must click **"Grant admin consent"** in the API Permissions blade of the App Registration.
    *   **Secrets**: Application (Client) ID and Client Secret.
4.  **Target SharePoint Document Library**:
    *   Get the `Drive ID`. (Graph Explorer: `GET https://graph.microsoft.com/v1.0/sites/{site-id}/drives`).

## Configuration

### 1. `local.settings.json` (Local Development)

You can use either a Connection String OR Managed Identity (if your local user has permissions).

```json
{
  "IsEncrypted": false,
  "Values": {
    "AzureWebJobsStorage": "UseDevelopmentStorage=true",
    "FUNCTIONS_WORKER_RUNTIME": "python",
    
    # OPTION A: Connection String
    # "SourceBlobConnection": "DefaultEndpointsProtocol=https;AccountName=...",

    # OPTION B: Managed Identity / Identity-Based Connection (Recommended)
    # Ensure your local account has "Storage Blob Data Owner" role on the storage account
    "SourceBlobConnection__serviceUri": "https://<your-storage-account>.blob.core.windows.net",

    "SPO_TENANT_ID": "your-tenant-id",
    "SPO_CLIENT_ID": "your-client-id-app-registration",
    "SPO_CLIENT_SECRET": "your-client-secret",
    "SPO_SITE_ID": "site-name-or-id",
    "SPO_DRIVE_ID": "document-library-name-or-id",
    "SPO_CONFLICT_BEHAVIOR": "replace" 
  }
}
```

### 2. Azure Environment (Production)

**Identity Setup:**
1.  Enable **System Assigned Identity** on your Function App.
2.  Navigate to your **Storage Account** -> **Access Control (IAM)**.
3.  Add Role Assignment: **Storage Blob Data Contributor** -> Assign to your Function App's Managed Identity.
    > **IMPORTANT:** This role is **required** for the Blob Trigger to work with Managed Identity. The Function App needs permission to read the blob container logs and metadata to detect new files. Without `Storage Blob Data Owner` (or `Storage Blob Data Contributor`), the trigger will fail to fire.

**App Settings:**
*   `SourceBlobConnection__serviceUri`: `https://<storage-account>.blob.core.windows.net`
*   `SPO_TENANT_ID`: The Tenant ID.
*   `SPO_CLIENT_ID`: The App Registration Client ID.
*   `SPO_CLIENT_SECRET`: The Client Secret.
*   `SPO_SITE_ID`: The SharePoint Site Name (e.g., `my-site`) or the full Site ID.
*   `SPO_DRIVE_ID`: The Document Library Name (e.g., `Documents`) or the Drive ID.
*   `SPO_CONFLICT_BEHAVIOR`: (Optional) `replace` (default), `fail`, or `rename`. Controls what happens if the file already exists.

## Deployment

1.  Install dependencies:
    ```bash
    pip install -r requirements.txt
    ```
2.  Deploy to Azure:
    ```bash
    func azure functionapp publish <APP_NAME>
    ```

## Logic Flow

1.  **Blob Trigger**: Detects new file in `input-files` container. Uses Managed Identity if configured.
2.  **Orchestrator**: Coordinates the upload task.
3.  **Activity**: 
    - Downloads file stream from Blob Storage.
    - Authenticates to Microsoft Graph using `ClientSecretCredential`.
    - **Smart Upload**:
        - **< 4MB**: Direct PUT upload.
        - **> 4MB**: Creates upload session (`createUploadSession`) and uploads in 10MB chunks.
