import os
import re
import json
import logging
from datetime import datetime
from typing import List, Dict, Optional
import io
from dotenv import load_dotenv
from azure.storage.blob import BlobServiceClient
import docx

load_dotenv(override=True)

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

class MeetingProcessor:
    def __init__(self):
        self.storage_account_name = os.getenv('STORAGE_ACCOUNT_NAME', 'fundaechatbot')
        self.container_name = os.getenv('CONTAINER_NAME', 'video-metadata')
        self.blob_connection = os.getenv('AZURE_BLOB_CONNECTION')
        
        self.blob_service = BlobServiceClient.from_connection_string(self.blob_connection)
        self.container_client = self.blob_service.get_container_client(self.container_name)
        
        logger.info("Meeting processor initialized")
    
    def extract_docx_text(self, content: bytes) -> str:
        try:
            doc = docx.Document(io.BytesIO(content))
            paragraphs = []
            for para in doc.paragraphs:
                text = para.text.strip()
                if text:
                    paragraphs.append(text)
            return '\n'.join(paragraphs)
        except Exception as e:
            logger.error(f"Error extracting DOCX: {e}")
            return ""
    
    def clean_text_chunk(self, text: str) -> str:
        if not text:
            return ""
        
        # Remove extra whitespace
        text = re.sub(r'\s+', ' ', text)
        text = text.strip()
        
        # Clean transcript artifacts
        text = re.sub(r'\[BLANK_AUDIO\]', '', text)
        text = re.sub(r'\[INAUDIBLE\]', '[unclear]', text)
        text = re.sub(r'\[MUSIC\]', '', text)
        text = re.sub(r'\[NOISE\]', '', text)
        
        return text
    
    def extract_chunks_with_timestamps(self, text: str, meeting_name: str, video_filename: str) -> List[Dict]:
        chunks = []
        
        lines = text.split('\n')
        
        current_chunk = {
            'video': video_filename,
            'start_time': '00:00:00',
            'speaker': 'Unknown',
            'raw_text': '',
            'text': '',
            'meeting_name': meeting_name
        }
        
        # Patterns for timestamps and speakers
        timestamp_patterns = [
            r'(\d{1,2}:\d{2}:\d{2})',
            r'(\d{1,2}:\d{2})',
            r'\[(\d{2}:\d{2}:\d{2})\]'
        ]
        
        speaker_patterns = [
            r'^([A-Z][a-z]+ [A-Z][a-z]+)$',
            r'^([A-Z][a-z]+ [A-Z][a-z]+)\s*:?',
            r'^([A-Z][a-z]+)\s*:',
            r'^([A-Z][a-z]+ [A-Z]\.?)\s*:?',
            r'^([A-Z]{2,})\s*:?',
        ]
        
        chunk_content = []
        
        for line in lines:
            line = line.strip()
            if not line:
                continue
                
            # Check for timestamp
            timestamp_found = None
            for pattern in timestamp_patterns:
                match = re.search(pattern, line)
                if match:
                    timestamp_found = match.group(1)
                    # Normalize timestamp format
                    if len(timestamp_found.split(':')) == 2:
                        timestamp_found = f"00:{timestamp_found}"
                    # Zero-pad parts
                    parts = timestamp_found.split(':')
                    if len(parts) == 3:
                        timestamp_found = f"{parts[0].zfill(2)}:{parts[1].zfill(2)}:{parts[2].zfill(2)}"
                    break
            
            # Check for speaker
            speaker_found = None
            speaker_cleaned_line = line
            
            for pattern in speaker_patterns:
                match = re.match(pattern, line)
                if match:
                    potential_speaker = match.group(1).strip()
                    if len(potential_speaker.split()) <= 3 and any(c.isupper() for c in potential_speaker):
                        speaker_found = potential_speaker
                        speaker_cleaned_line = re.sub(pattern, '', line).strip()
                        break
            
            # Save chunk if new timestamp or speaker found
            if (timestamp_found or speaker_found) and chunk_content:
                raw_chunk_text = '\n'.join(chunk_content)
                if raw_chunk_text.strip():
                    current_chunk['raw_text'] = raw_chunk_text
                    current_chunk['text'] = self.clean_text_chunk(raw_chunk_text)
                    
                    if current_chunk['text']:
                        chunks.append(current_chunk.copy())
                
                chunk_content = []
                
                if timestamp_found:
                    current_chunk['start_time'] = timestamp_found
                if speaker_found:
                    current_chunk['speaker'] = speaker_found
            
            # Add content to current chunk
            content_to_add = speaker_cleaned_line if speaker_found else line
            
            # Remove timestamps from content
            for pattern in timestamp_patterns:
                content_to_add = re.sub(pattern, '', content_to_add).strip()
            
            if content_to_add:
                chunk_content.append(content_to_add)
        
        # Don't forget the last chunk
        if chunk_content:
            raw_chunk_text = '\n'.join(chunk_content)
            if raw_chunk_text.strip():
                current_chunk['raw_text'] = raw_chunk_text
                current_chunk['text'] = self.clean_text_chunk(raw_chunk_text)
                
                if current_chunk['text']:
                    chunks.append(current_chunk.copy())
        
        # Create fallback chunk if nothing found
        if not chunks and text.strip():
            chunks.append({
                'video': video_filename,
                'start_time': '00:00:00',
                'speaker': 'Unknown',
                'raw_text': text,
                'text': self.clean_text_chunk(text),
                'meeting_name': meeting_name
            })
        
        logger.info(f"Extracted {len(chunks)} chunks from {meeting_name}")
        return chunks
    
    def get_video_filename_for_transcript(self, transcript_name: str) -> str:
        base_name = transcript_name.replace('.docx', '').replace('.txt', '').replace('.vtt', '')
        video_filename = f"{base_name}.mp4"
        
        try:
            video_blobs = self.container_client.list_blobs(name_starts_with="videos/")
            for blob in video_blobs:
                blob_name = blob.name.split('/')[-1]
                if base_name in blob_name and blob_name.endswith('.mp4'):
                    return blob_name
        except Exception as e:
            logger.debug(f"Could not find video file for {transcript_name}: {e}")
        
        return video_filename
    
    def process_transcript(self, blob_name: str) -> Optional[List[Dict]]:
        try:
            blob_client = self.container_client.get_blob_client(blob_name)
            content = blob_client.download_blob().readall()
            
            filename = blob_name.split('/')[-1]
            meeting_name = filename.replace('.docx', '').replace('.txt', '').replace('.vtt', '')
            
            video_filename = self.get_video_filename_for_transcript(filename)
            
            # Extract text based on file type
            if filename.endswith('.docx'):
                raw_text = self.extract_docx_text(content)
            elif filename.endswith('.txt'):
                raw_text = content.decode('utf-8', errors='ignore')
            elif filename.endswith('.vtt'):
                raw_text = content.decode('utf-8', errors='ignore')
            else:
                logger.warning(f"Unsupported file type: {filename}")
                return None
            
            if not raw_text.strip():
                logger.warning(f"No text content found in {filename}")
                return None
            
            chunks = self.extract_chunks_with_timestamps(raw_text, meeting_name, video_filename)
            
            logger.info(f"Processed {filename} -> {len(chunks)} chunks")
            return chunks
            
        except Exception as e:
            logger.error(f"Error processing {blob_name}: {e}")
            return None
    
    def save_chunks_to_metadata_folder(self, chunks: List[Dict], meeting_name: str) -> bool:
        try:
            metadata_path = f"metadata/{meeting_name}_chunks.json"
            
            metadata_blob_client = self.container_client.get_blob_client(metadata_path)
            
            json_content = json.dumps(chunks, indent=2, ensure_ascii=False)
            
            metadata_blob_client.upload_blob(
                json_content,
                overwrite=True,
                content_type='application/json'
            )
            
            logger.info(f"Saved {len(chunks)} chunks to {metadata_path}")
            return True
            
        except Exception as e:
            logger.error(f"Error saving chunks for {meeting_name}: {e}")
            return False
    
    def process_all_transcripts(self):
        logger.info("Processing all transcripts...")
        
        transcript_blobs = []
        try:
            blobs = self.container_client.list_blobs(name_starts_with="transcripts/")
            for blob in blobs:
                if blob.name.endswith(('.docx', '.txt', '.vtt')):
                    transcript_blobs.append(blob.name)
        except Exception as e:
            logger.error(f"Error listing transcript blobs: {e}")
            return
        
        if not transcript_blobs:
            logger.warning("No transcript files found")
            return
        
        logger.info(f"Found {len(transcript_blobs)} transcript files")
        
        success_count = 0
        total_chunks = 0
        
        for i, blob_name in enumerate(transcript_blobs, 1):
            filename = blob_name.split('/')[-1]
            meeting_name = filename.replace('.docx', '').replace('.txt', '').replace('.vtt', '')
            
            logger.info(f"[{i}/{len(transcript_blobs)}] Processing: {filename}")
            
            chunks = self.process_transcript(blob_name)
            
            if chunks:
                if self.save_chunks_to_metadata_folder(chunks, meeting_name):
                    success_count += 1
                    total_chunks += len(chunks)
                    
                    if chunks:
                        sample_chunk = chunks[0]
                        logger.info(f"Sample - Speaker: {sample_chunk['speaker']}, Time: {sample_chunk['start_time']}")
                        logger.info(f"Text: {sample_chunk['text'][:100]}...")
        
        logger.info(f"Processing complete: {success_count}/{len(transcript_blobs)} files")
        logger.info(f"Total chunks extracted: {total_chunks}")

def main():
    processor = MeetingProcessor()
    processor.process_all_transcripts()

if __name__ == "__main__":
    main()