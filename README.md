# YouTube Channel Shorts Downloader and Uploader

This application downloads YouTube Shorts from a channel and uploads them to DigitalOcean Spaces with public access, while tracking all video information in an Excel file.

## Features

- Download YouTube Shorts (videos under 60 seconds) from any channel
- Upload videos to DigitalOcean Spaces with public access
- Automatically organize videos in `youtubeVideos/` folder in your bucket
- Track all videos in an Excel file with public URLs and metadata
- Clean up temporary files automatically
- **Rate limiting**: 60-second delays between downloads to respect YouTube servers
- **Multiple download strategies**: Android, iOS, and Web clients for maximum success

## Requirements

- Python 3.7+
- DigitalOcean Spaces account
- YouTube channel URL

## Installation

1. Clone or download this project
2. Install dependencies:
```bash
pip install -r requirements.txt
```

3. (Optional) Copy `.env.example` to `.env` and configure:
```bash
cp .env.example .env
```

## Configuration

The DigitalOcean Spaces credentials are already configured in the code with the provided values:
- Access Key: `DO00QY49VAUHRE4FMF4Y`
- Secret Key: `0U1OEdDC/EL2GgM5bgydlG00B68SR71RvSS4Rf1Kado`
- Bucket: `cekfisi`
- Region: `fra1`
- Endpoint: `https://fra1.digitaloceanspaces.com`

If you want to use different credentials, edit the values in `config.py` or set them in your `.env` file.

## Usage

Run the script with a YouTube channel URL:

```bash
python main.py "https://www.youtube.com/@channelname"
```

With custom maximum number of videos (default is 50):
```bash
python main.py "https://www.youtube.com/@channelname" 25
```

### Channel URL Formats

You can use any of these formats:
- `https://www.youtube.com/@channelname`
- `https://www.youtube.com/c/channelname`
- `https://www.youtube.com/channel/UCxxxxxxxxxxxxxxxxxxxxx`
- `https://www.youtube.com/user/username`

## Output

1. **Excel File**: `youtube_videos_tracker.xlsx` will be created with columns:
   - Video ID
   - Title
   - Public URL (DigitalOcean Spaces link)
   - Duration (seconds)
   - Upload Date
   - Channel
   - Original URL
   - Download Date

2. **DigitalOcean Spaces**: Videos will be uploaded to:
   - Bucket: `cekfisi`
   - Folder: `youtubeVideos/`
   - Access: Public (readable by anyone)
   - URL format: `https://fra1.digitaloceanspaces.com/cekfisi/youtubeVideos/VideoTitle_VideoID.mp4`

## Examples

```bash
# Download shorts from a specific channel
python main.py "https://www.youtube.com/@examplechannel"

# Download maximum 10 shorts
python main.py "https://www.youtube.com/@examplechannel" 10
```

## Notes

- Only videos under 60 seconds (YouTube Shorts) will be downloaded
- Videos are temporarily downloaded and then cleaned up after upload
- The script will skip videos that fail to download or upload
- Progress and errors are logged to the console
- Public URLs in the Excel file can be used directly to access videos

## Troubleshooting

1. **No videos found**: Make sure the channel has YouTube Shorts (videos under 60 seconds)
2. **Upload errors**: Check your DigitalOcean Spaces credentials and bucket permissions
3. **Download errors**: Some videos might be region-restricted or unavailable

## File Structure

```
youtubedownloader/
├── main.py                    # Main application
├── config.py                  # Configuration settings
├── requirements.txt           # Python dependencies
├── .env.example              # Environment variables example
├── README.md                 # This file
├── temp_downloads/           # Temporary download folder (auto-created)
└── youtube_videos_tracker.xlsx  # Excel output (auto-created)
```