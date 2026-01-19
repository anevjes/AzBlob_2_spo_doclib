import azure.functions as func
import azure.durable_functions as df
from azure.identity import ClientSecretCredential, DefaultAzureCredential
from azure.storage.blob import BlobClient
import logging
import os
import requests

app = df.DFApp(http_auth_level=func.AuthLevel.ANONYMOUS)

# Blob Trigger - Starts the orchestration
@app.blob_trigger(arg_name="myblob", path="video-input/{name}", connection="SourceBlobConnection")
@app.durable_client_input(client_name="client")
async def blob_trigger_start(myblob: func.InputStream, client: df.DurableOrchestrationClient):
    """
    Function triggered when a blob is added to the 'input-files' container.
    """
    logging.info(f"Python Blob trigger processing blob \n"
                 f"Name: {myblob.name} \n"
                 f"Blob Size: {myblob.length} bytes")
    
    instance_id = await client.start_new("upload_orchestrator", client_input=myblob.name)
    logging.info(f"Started orchestration with ID = '{instance_id}'.")

# Orchestrator
@app.orchestration_trigger(context_name="context")
def upload_orchestrator(context: df.DurableOrchestrationContext):
    """
    Orchestrates the upload process.
    """
    blob_path = context.get_input()
    result = yield context.call_activity("upload_to_spo_activity", blob_path)
    return result

# Activity - Upload to SharePoint
@app.activity_trigger(input_name="blobPath")
def upload_to_spo_activity(blobPath: str):
    """
    Downloads the file from Blob Storage and uploads it to SharePoint Online.
    """
    logging.info(f"Activity Triggered for blob: {blobPath}")
    
    # 1. Download file from Blob Storage
    # When using Managed Identity, SourceBlobConnection needs to be the service URI endpoint
    # e.g., "https://<storage_account_name>.blob.core.windows.net/"
    # For trigger connection "SourceBlobConnection", Azure Functions runtime handles auth if configured correctly (SourceBlobConnection__serviceUri).
    
    # However, inside this activity, we need to manually create the client.
    # If SourceBlobConnection is a connection string, use from_connection_string.
    # If it is a Managed Identity setup, we need the account URL and DefaultAzureCredential.
    
    blob_connection_value = os.environ.get("SourceBlobConnection")
    blob_service_uri = os.environ.get("SourceBlobConnection__serviceUri") # Standard pattern for identity-based connections

    # blobPath is likely "input-files/filename.ext"
    try:
        container_name, blob_name = blobPath.split('/', 1)
        
        blob_client = None

        if blob_service_uri:
            # Managed Identity Path
            logging.info(f"Connecting to Blob Storage using Managed Identity: {blob_service_uri}")
            token_credential = DefaultAzureCredential()
            # Construct blob URL: https://account.blob.core.windows.net/container/blob
            # Assuming serviceUri ends with / or not, handle safely
            base_uri = blob_service_uri.rstrip('/')
            blob_url = f"{base_uri}/{container_name}/{blob_name}"
            
            blob_client = BlobClient.from_blob_url(blob_url, credential=token_credential)
        elif blob_connection_value and "AccountKey=" in blob_connection_value:
             # Connection String Path
            logging.info("Connecting to Blob Storage using Connection String.")
            blob_client = BlobClient.from_connection_string(
                blob_connection_value, container_name, blob_name
            )
        else:
             raise ValueError("SourceBlobConnection not configured correctly for either Connection String or Managed Identity (SourceBlobConnection__serviceUri).")
        
        # Get Blob Properties to get the size
        blob_props = blob_client.get_blob_properties()
        file_size = blob_props.size
        logging.info(f"Processing blob: {blob_name} ({file_size} bytes)")

        # 2. Upload to SharePoint Online (via Microsoft Graph)
        tenant_id = os.environ.get("SPO_TENANT_ID")
        client_id = os.environ.get("SPO_CLIENT_ID")
        client_secret = os.environ.get("SPO_CLIENT_SECRET")
        drive_id_input = os.environ.get("SPO_DRIVE_ID") # This can be a Name or ID
        site_id_input = os.environ.get("SPO_SITE_ID")   # This can be a Name or ID

        if not all([tenant_id, client_id, client_secret, drive_id_input, site_id_input]):
            raise ValueError("One or more SPO environment variables are missing. Ensure SPO_TENANT_ID, SPO_CLIENT_ID, SPO_CLIENT_SECRET, SPO_DRIVE_ID, and SPO_SITE_ID are set.")

        # Get JWT Token for Graph API
        credential = ClientSecretCredential(tenant_id, client_id, client_secret)
        token = credential.get_token("https://graph.microsoft.com/.default")
        access_token = token.token
        
        # --- RESOLVE SITE ID AND DRIVE ID ---
        headers = {"Authorization": f"Bearer {access_token}"}
        
        # A. Resolve Site ID
        # If input has no commas, assume it's a Name (e.g. 'arian-test') and search.
        # Valid Graph Site IDs usually look like: hostname.sharepoint.com,uuid,uuid
        if "," not in site_id_input:
            logging.info(f"Looking up Site ID for name: '{site_id_input}'")
            # Search for the site
            search_url = f"https://graph.microsoft.com/v1.0/sites?search={site_id_input}"
            search_resp = requests.get(search_url, headers=headers)
            if search_resp.status_code == 200:
                sites = search_resp.json().get("value", [])
                if sites:
                    # Use the first match
                    real_site_id = sites[0]["id"]
                    logging.info(f"Resolved Site Name '{site_id_input}' to ID: {real_site_id}")
                else:
                    raise ValueError(f"Site with name '{site_id_input}' not found.")
            else:
                 raise Exception(f"Failed to search for site: {search_resp.text}")
        else:
            real_site_id = site_id_input

        # B. Resolve Drive ID (Document Library)
        # We need to find the drive (library) inside the resolved site.
        # We list drives and match by name.
        logging.info(f"Looking up Drive ID for: '{drive_id_input}' in site {real_site_id}")
        drives_url = f"https://graph.microsoft.com/v1.0/sites/{real_site_id}/drives"
        drives_resp = requests.get(drives_url, headers=headers)
        
        drive_id = None
        if drives_resp.status_code == 200:
            drives = drives_resp.json().get("value", [])
            # Try to match Name or URL (webUrl)
            for d in drives:
                # Check name (e.g. "Documents")
                if d.get("name") == drive_id_input:
                    drive_id = d["id"]
                    break
                # Check URL decoded name if needed, or specialized logic?
                # Sometimes "Documents" maps to "Shared Documents" in display but "Documents" in name.
        else:
             raise Exception(f"Failed to list drives: {drives_resp.text}")
        
        if not drive_id:
            # Fallback: Check if input looks like a UUID (simple check)
            # If the user provided an actual Drive ID, we might have missed it if we only looked for names.
            # But we can't easily verify if a string is a Drive ID without a GET call.
            # Let's assume if it's alphanumeric and long, it might be an ID.
            # For robustness: If not found by name, assume it IS the ID.
            logging.warning(f"Drive with name '{drive_id_input}' not found in list. Assuming input is a Drive ID.")
            drive_id = drive_id_input

        logging.info(f"Using Drive ID: {drive_id}")
        # ------------------------------------
        
        # Destination filename (just the file part)
        destination_filename = blob_name.split('/')[-1]

        # Use 4MB as threshold for simple vs chunked upload
        LARGE_FILE_THRESHOLD = 4 * 1024 * 1024 

        if file_size < LARGE_FILE_THRESHOLD:
            # SMALL FILE UPLOAD (< 4MB)
            logging.info(f"Small file detected. Performing direct upload for {destination_filename}...")
            
            download_stream = blob_client.download_blob()
            file_content = download_stream.readall()
            
            upload_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{destination_filename}:/content"
            headers = {
                "Authorization": f"Bearer {access_token}",
                "Content-Type": "application/octet-stream"
            }
            response = requests.put(upload_url, headers=headers, data=file_content)
            
            if response.status_code in [200, 201]:
                return f"Success: {destination_filename} uploaded (Direct)."
            else:
                raise Exception(f"Direct upload failed: {response.text}")

        else:
            # LARGE FILE UPLOAD (Upload Session, supports > 500MB)
            logging.info(f"Large file detected. Creating Upload Session for {destination_filename}...")
            
            # 1. Create Upload Session
            # Handle various use cases: prepare URL (encoded) and Body (conflict behavior)
            import urllib.parse
            encoded_filename = urllib.parse.quote(destination_filename)
            create_session_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{encoded_filename}:/createUploadSession"
            
            headers = {
                "Authorization": f"Bearer {access_token}",
                "Content-Type": "application/json"
            }

            logging.debug(f"Creating upload session with URL: {create_session_url}")

            
            # Conflict behavior can be 'fail', 'replace', or 'rename'. Default to 'replace' if not set.
            conflict_behavior = os.environ.get("SPO_CONFLICT_BEHAVIOR", "replace")
            
            body = {
                "item": {
                    "@microsoft.graph.conflictBehavior": conflict_behavior,
                    "name": destination_filename
                }
            }
            
            session_resp = requests.post(create_session_url, headers=headers, json=body)
            # session_resp = requests.post(create_session_url, headers=headers)
            if session_resp.status_code not in [200, 201, 202]:
                raise Exception(f"Failed to create upload session: {session_resp.text}, Status Code: {session_resp.status_code}")
            
            upload_url = session_resp.json()["uploadUrl"]
            
            # 2. Upload chunks
            # Chunk size must be multiple of 32768 (320 KB). Using 10 MB for efficiency.
            CHUNK_SIZE = 10 * 1024 * 1024 
            offset = 0
            
            while offset < file_size:
                length = min(CHUNK_SIZE, file_size - offset)
                end = offset + length
                
                # Download chunk from Blob
                # logging.info(f"Downloading chunk {offset}-{end} from blob...")
                chunk_data = blob_client.download_blob(offset=offset, length=length).readall()
                
                # Upload chunk to SPO
                # Range header format: "bytes start-end/total" (end is inclusive)
                range_header = f"bytes {offset}-{end - 1}/{file_size}"
                headers = {
                    "Content-Length": str(length),
                    "Content-Range": range_header
                }
                
                logging.info(f"Uploading chunk {range_header}...")
                chunk_resp = requests.put(upload_url, headers=headers, data=chunk_data)
                
                if chunk_resp.status_code not in [200, 201, 202]:
                    raise Exception(f"Chunk upload failed at {offset}: {chunk_resp.text}")
                
                offset = end
            
            logging.info("Large file upload completed successfully.")
            return f"Success: {destination_filename} uploaded (Chunked)."

    except Exception as e:
        logging.error(f"Error in upload_to_spo_activity: {str(e)}")
        raise e
