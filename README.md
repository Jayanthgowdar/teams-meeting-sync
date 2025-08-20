# Teams Meeting Sync Service

A service that automatically syncs Microsoft Teams meeting recordings and transcripts from SharePoint to Azure Blob Storage, with automatic transcript processing and JSON generation.

## Features

- **Automatic sync** of videos and transcripts from SharePoint
- **JSON generation** for transcript data with speaker detection and timestamps  
- **Production-ready** with retry logic and error handling
- **Docker support** for easy deployment
- **Health monitoring** with status endpoints

## Quick Start

1. **Clone and setup**:
```bash
git clone <repository-url>
cd teams-meeting-sync
cp .env.example .env
```

2. **Configure environment** (edit `.env`):
```bash
TENANT_ID=your-tenant-id
CLIENT_ID=your-client-id  
CLIENT_SECRET=your-client-secret
AZURE_BLOB_CONNECTION=your-connection-string
CONTAINER_NAME=video-metadata
```

3. **Run with Docker**:
```bash
docker-compose up -d
```

4. **Or run locally**:
```bash
pip install -r requirements.txt
python production_service.py
```

## Configuration

### Required Environment Variables

- `TENANT_ID` - Azure AD tenant ID
- `CLIENT_ID` - App registration client ID  
- `CLIENT_SECRET` - App registration secret
- `AZURE_BLOB_CONNECTION` - Blob storage connection string
- `CONTAINER_NAME` - Target container name

### Optional Settings

- `SYNC_INTERVAL_MINUTES` - Sync frequency (default: 30)
- `STORAGE_ACCOUNT_NAME` - Storage account name

## Usage

The service automatically:

1. **Scans SharePoint** for new videos/transcripts every 30 minutes
2. **Downloads and uploads** to Azure Blob Storage
3. **Processes transcripts** into structured JSON format
4. **Logs progress** and maintains sync state

### Manual Processing

To process existing transcripts:
```bash
python meeting_processor.py
```

## JSON Output Format

Transcripts are converted to JSON with this structure:
```json
{
  "video": "meeting-video.mp4",
  "start_time": "00:02:30", 
  "speaker": "John Doe",
  "raw_text": "Original transcript text",
  "text": "Cleaned transcript text",
  "meeting_name": "Daily Standup"
}
```

## Storage Structure

```
Container: video-metadata/
├── videos/          # MP4 meeting recordings
├── transcripts/     # Original transcript files  
└── metadata/        # Generated JSON files
```

## Monitoring

- **Logs**: Check `sync.log` for detailed operation logs
- **Health**: Service logs system status every 5 minutes
- **Docker**: Use `docker-compose logs -f` to follow logs

## Requirements

- Python 3.11+
- Azure AD app registration with SharePoint permissions
- Azure Blob Storage account
- Access to SharePoint site with meeting files

## Development

1. **Install dependencies**:
```bash
pip install -r requirements.txt
```

2. **Set up environment**:
```bash
cp .env.example .env
# Edit .env with your credentials
```

3. **Run locally**:
```bash
python production_service.py
```

## Production Deployment

### Docker (Recommended)

```bash
# Build and start
docker-compose up -d

# Check status  
docker-compose ps

# View logs
docker-compose logs -f

# Stop service
docker-compose down
```

### Manual Deployment

```bash
# Install dependencies
pip install -r requirements.txt

# Run service
python production_service.py
```

## Troubleshooting

**Common Issues:**

- **Authentication errors**: Verify tenant ID, client ID, and secret
- **Permission errors**: Ensure app has SharePoint read permissions
- **Storage errors**: Check blob connection string and container exists
- **Sync issues**: Review logs for specific error messages

**Debugging:**

```bash
# Check service logs
tail -f sync.log

# Test connectivity
python -c "from production_service import TeamsSyncService; s=TeamsSyncService(); s.health_check()"
```

## License

MIT License