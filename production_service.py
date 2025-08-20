import os
import time
import logging
import json
import schedule
from datetime import datetime
from typing import Dict, List
import threading
import requests
from msal import ConfidentialClientApplication
from azure.storage.blob import BlobServiceClient
from dotenv import load_dotenv

load_dotenv(override=True)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('sync.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

class TeamsSyncService:
    def __init__(self):
        self.running = True
        self.sync_interval = 30  # minutes
        
        # Azure Blob Storage
        self.blob_connection = os.getenv('AZURE_BLOB_CONNECTION')
        self.container_name = os.getenv('CONTAINER_NAME', 'video-metadata')
        self.blob_service = BlobServiceClient.from_connection_string(self.blob_connection)
        self.container_client = self.blob_service.get_container_client(self.container_name)
        
        # SharePoint/Graph API
        self.tenant_id = os.getenv('TENANT_ID')
        self.client_id = os.getenv('CLIENT_ID')
        self.client_secret = os.getenv('CLIENT_SECRET')
        
        self.msal_app = ConfidentialClientApplication(
            self.client_id,
            authority=f"https://login.microsoftonline.com/{self.tenant_id}",
            client_credential=self.client_secret,
        )
        
        self._refresh_token()
        self.processed_files = self._load_processed_files()
        
        # Ensure container exists
        try:
            self.container_client.create_container()
        except:
            pass
        
        logger.info("Teams sync service initialized")
    
    def _refresh_token(self):
        result = self.msal_app.acquire_token_for_client(
            scopes=["https://graph.microsoft.com/.default"]
        )
        if "access_token" in result:
            self.access_token = result["access_token"]
            self.headers = {'Authorization': f'Bearer {self.access_token}'}
        else:
            raise Exception("Failed to authenticate with Graph API")
    
    def _load_processed_files(self) -> Dict:
        try:
            if os.path.exists('processed_files.json'):
                with open('processed_files.json', 'r') as f:
                    return json.load(f)
        except:
            pass
        return {'videos': [], 'transcripts': [], 'json_files': []}
    
    def _save_processed_files(self):
        with open('processed_files.json', 'w') as f:
            json.dump(self.processed_files, f, indent=2)
    
    def get_sharepoint_files(self) -> Dict[str, List[Dict]]:
        max_retries = 3
        for attempt in range(max_retries):
            try:
                # Get site
                site_url = f"https://graph.microsoft.com/v1.0/sites/fundaeai.sharepoint.com:/sites/fundaeGeneralandHR"
                site_response = requests.get(site_url, headers=self.headers)
                
                if site_response.status_code == 401:
                    self._refresh_token()
                    site_response = requests.get(site_url, headers=self.headers)
                
                site_id = site_response.json()['id']
                
                # Get drives
                drives_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"
                drives_response = requests.get(drives_url, headers=self.headers)
                
                files = {'videos': [], 'transcripts': []}
                
                for drive in drives_response.json()['value']:
                    if drive['name'] == 'Documents':
                        drive_id = drive['id']
                        
                        # Get videos
                        videos_path = "Public HR/Knowledge/Daily Meeting/Videos"
                        videos_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{videos_path}:/children"
                        videos_response = requests.get(videos_url, headers=self.headers)
                        
                        if videos_response.status_code == 200:
                            for item in videos_response.json()['value']:
                                if item.get('file') and item['name'].lower().endswith('.mp4'):
                                    files['videos'].append({
                                        'name': item['name'],
                                        'size': item['size'],
                                        'id': item['id'],
                                        'download_url': item.get('@microsoft.graph.downloadUrl'),
                                        'modified': item.get('lastModifiedDateTime')
                                    })
                        
                        # Get transcripts
                        transcripts_path = "Public HR/Knowledge/Daily Meeting/Transcripts"
                        transcripts_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{transcripts_path}:/children"
                        transcripts_response = requests.get(transcripts_url, headers=self.headers)
                        
                        if transcripts_response.status_code == 200:
                            for item in transcripts_response.json()['value']:
                                if item.get('file') and item['name'].lower().endswith(('.docx', '.txt', '.vtt')):
                                    files['transcripts'].append({
                                        'name': item['name'],
                                        'size': item['size'],
                                        'id': item['id'],
                                        'download_url': item.get('@microsoft.graph.downloadUrl'),
                                        'modified': item.get('lastModifiedDateTime')
                                    })
                        break
                
                return files
                
            except Exception as e:
                logger.error(f"Attempt {attempt + 1} failed: {e}")
                if attempt < max_retries - 1:
                    time.sleep(5)
                else:
                    raise
    
    def upload_file_to_blob(self, file_info: Dict, file_type: str) -> bool:
        filename = file_info['name']
        
        if filename in self.processed_files[file_type]:
            return True
        
        max_retries = 3
        for attempt in range(max_retries):
            try:
                logger.info(f"Downloading {filename}")
                
                response = requests.get(
                    file_info['download_url'],
                    headers=self.headers,
                    stream=True,
                    timeout=None
                )
                
                if response.status_code == 200:
                    blob_path = f"{file_type}/{filename}"
                    blob_client = self.container_client.get_blob_client(blob_path)
                    
                    logger.info(f"Uploading {filename}")
                    blob_client.upload_blob(
                        response.content if file_info['size'] < 64*1024*1024 else response.raw,
                        overwrite=True,
                        metadata={
                            'source': 'SharePoint',
                            'uploaded': datetime.now().isoformat(),
                            'sharepoint_id': file_info.get('id', '')
                        }
                    )
                    
                    self.processed_files[file_type].append(filename)
                    self._save_processed_files()
                    
                    logger.info(f"Successfully uploaded {filename}")
                    
                    # Create JSON for transcripts
                    if file_type == 'transcripts':
                        self.create_json_from_transcript(filename)
                    
                    return True
                
            except Exception as e:
                logger.error(f"Upload attempt {attempt + 1} failed for {filename}: {e}")
                if attempt < max_retries - 1:
                    time.sleep(10)
        
        return False
    
    def create_json_from_transcript(self, transcript_name: str) -> bool:
        try:
            json_filename = transcript_name.replace('.docx', '_chunks.json').replace('.txt', '_chunks.json').replace('.vtt', '_chunks.json')
            if json_filename in self.processed_files['json_files']:
                return True
            
            # Download transcript
            blob_path = f"transcripts/{transcript_name}"
            blob_client = self.container_client.get_blob_client(blob_path)
            content = blob_client.download_blob().readall()
            
            # Basic text processing
            if transcript_name.endswith('.docx'):
                text = content.decode('utf-8', errors='ignore')
            else:
                text = content.decode('utf-8', errors='ignore')
            
            # Clean text
            import re
            text = re.sub(r'\[.*?\]', '', text)
            text = re.sub(r'\n\s*\n', '\n', text)
            text = text.strip()
            
            # Create chunks
            chunks = []
            lines = text.split('\n')
            current_speaker = 'Unknown'
            current_text = ''
            
            for line in lines:
                line = line.strip()
                if not line:
                    continue
                
                # Detect speaker changes
                if ':' in line and len(line.split(':')[0]) < 50:
                    # Save previous chunk
                    if current_text:
                        chunks.append({
                            'video': transcript_name.replace('.docx', '.mp4').replace('.txt', '.mp4').replace('.vtt', '.mp4'),
                            'start_time': '00:00:00',
                            'speaker': current_speaker,
                            'raw_text': current_text,
                            'text': current_text,
                            'meeting_name': transcript_name.split('-')[0] if '-' in transcript_name else transcript_name
                        })
                    
                    # Start new chunk
                    parts = line.split(':', 1)
                    current_speaker = parts[0].strip()
                    current_text = parts[1].strip() if len(parts) > 1 else ''
                else:
                    current_text += ' ' + line
            
            # Add final chunk
            if current_text:
                chunks.append({
                    'video': transcript_name.replace('.docx', '.mp4').replace('.txt', '.mp4').replace('.vtt', '.mp4'),
                    'start_time': '00:00:00',
                    'speaker': current_speaker,
                    'raw_text': current_text,
                    'text': current_text,
                    'meeting_name': transcript_name.split('-')[0] if '-' in transcript_name else transcript_name
                })
            
            # Upload JSON file
            json_blob_path = f"metadata/{json_filename}"
            json_blob_client = self.container_client.get_blob_client(json_blob_path)
            json_blob_client.upload_blob(
                json.dumps(chunks, indent=2),
                overwrite=True,
                metadata={
                    'source': 'AutoGenerated',
                    'created': datetime.now().isoformat(),
                    'transcript_source': transcript_name
                }
            )
            
            self.processed_files['json_files'].append(json_filename)
            self._save_processed_files()
            
            logger.info(f"Created JSON: {json_filename} ({len(chunks)} chunks)")
            return True
            
        except Exception as e:
            logger.error(f"Failed to create JSON for {transcript_name}: {e}")
            return False
    
    def sync_all_files(self):
        try:
            logger.info("Starting sync...")
            
            sharepoint_files = self.get_sharepoint_files()
            
            new_videos = 0
            new_transcripts = 0
            
            # Upload videos
            for video in sharepoint_files['videos']:
                if self.upload_file_to_blob(video, 'videos'):
                    if video['name'] not in self.processed_files['videos'][:-1]:
                        new_videos += 1
            
            # Upload transcripts
            for transcript in sharepoint_files['transcripts']:
                was_new = transcript['name'] not in self.processed_files['transcripts']
                
                if self.upload_file_to_blob(transcript, 'transcripts'):
                    if was_new:
                        new_transcripts += 1
            
            logger.info(f"Sync complete: +{new_videos} videos, +{new_transcripts} transcripts")
            
        except Exception as e:
            logger.error(f"Sync failed: {e}")
    
    def health_check(self):
        try:
            # Check connections
            list(self.container_client.list_blobs(name_starts_with="videos/"))
            self._refresh_token()
            
            # Count files
            videos = len([b for b in self.container_client.list_blobs(name_starts_with="videos/") if b.name.endswith('.mp4')])
            transcripts = len([b for b in self.container_client.list_blobs(name_starts_with="transcripts/") if b.name.endswith(('.docx', '.txt', '.vtt'))])
            jsons = len([b for b in self.container_client.list_blobs(name_starts_with="metadata/") if b.name.endswith('.json')])
            
            logger.info(f"Health OK - Storage: {videos} videos, {transcripts} transcripts, {jsons} JSON files")
            
        except Exception as e:
            logger.error(f"Health check failed: {e}")
    
    def run(self):
        schedule.every(self.sync_interval).minutes.do(self.sync_all_files)
        schedule.every(5).minutes.do(self.health_check)
        
        logger.info(f"Service started - syncing every {self.sync_interval} minutes")
        
        # Initial sync
        self.sync_all_files()
        self.health_check()
        
        # Main loop
        while self.running:
            try:
                schedule.run_pending()
                time.sleep(60)
                
            except KeyboardInterrupt:
                logger.info("Service stopped")
                break
            except Exception as e:
                logger.error(f"Service error: {e}")
                time.sleep(300)

if __name__ == "__main__":
    service = TeamsSyncService()
    service.run()