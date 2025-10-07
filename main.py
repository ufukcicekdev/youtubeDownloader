#!/usr/bin/env python3
import os
import sys
import tempfile
import time
from datetime import datetime
from config import Config
import boto3
from botocore.client import Config as BotoConfig
from openpyxl import Workbook, load_workbook
from yt_dlp import YoutubeDL
import logging

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# Settings
EXCEL_FILENAME = "youtube_videos_tracker.xlsx"
TEMP_DIR = "temp_downloads"

# Rate limiting settings to be respectful to YouTube servers
# - 60 seconds between video downloads
# - 10 seconds between download strategy attempts
# - Multiple strategies to ensure successful downloads
RATE_LIMIT_BETWEEN_VIDEOS = 60  # seconds
RATE_LIMIT_BETWEEN_STRATEGIES = 10  # seconds

# Create temp directory
os.makedirs(TEMP_DIR, exist_ok=True)

class YouTubeChannelDownloader:
    def __init__(self):
        # Initialize DigitalOcean Spaces client
        self.s3_client = boto3.client(
            's3',
            region_name=Config.AWS_S3_REGION_NAME,
            endpoint_url=Config.AWS_S3_ENDPOINT_URL,
            aws_access_key_id=Config.AWS_ACCESS_KEY_ID,
            aws_secret_access_key=Config.AWS_SECRET_ACCESS_KEY,
            config=BotoConfig(signature_version='s3v4')
        )
        
        # YT-DLP options for channel shorts
        self.ydl_opts = {
            'outtmpl': os.path.join(TEMP_DIR, '%(title)s_%(id)s.%(ext)s'),
            'format': 'best[ext=mp4][height<=720]/best[ext=mp4]/best[height<=720]/best',
            'writesubtitles': False,
            'writeautomaticsub': False,
            'ignoreerrors': False,  # Don't ignore errors to get proper videos
            'extractaudio': False,
            'audioformat': 'mp3',
            'quiet': False,
            'no_warnings': False,
            # Add options to handle API issues
            'extractor_args': {
                'youtube': {
                    'skip': ['hls', 'dash'],  # Skip problematic formats
                    'player_client': ['android', 'web'],  # Try different clients
                }
            },
            # Force video download, not just metadata
            'writeinfojson': False,
            'writethumbnail': False,
        }
    
    def get_channel_shorts(self, channel_url, max_videos=50):
        """Extract YouTube Shorts from a channel"""
        logger.info(f"Fetching shorts from channel: {channel_url}")
        
        # Configure yt-dlp for video extraction
        shorts_opts = {
            'outtmpl': os.path.join(TEMP_DIR, '%(title)s_%(id)s.%(ext)s'),
            'format': 'best[height<=720]/best',
            'writesubtitles': False,
            'writeautomaticsub': False,
            'ignoreerrors': True,
            'quiet': False,
            'extract_flat': True,  # Only get metadata first
            'playlistend': max_videos * 2,  # Get more videos to filter shorts from
        }
        
        try:
            with YoutubeDL(shorts_opts) as ydl:
                # Handle direct shorts URL or channel URL
                if '/shorts' in channel_url:
                    logger.info(f"Direct shorts URL detected: {channel_url}")
                    target_url = channel_url
                else:
                    # Try to construct shorts URL
                    if '@' in channel_url:
                        target_url = channel_url.rstrip('/') + '/shorts'
                    else:
                        target_url = channel_url.rstrip('/') + '/shorts'
                    logger.info(f"Trying shorts URL: {target_url}")
                
                try:
                    # First try the shorts URL
                    channel_info = ydl.extract_info(target_url, download=False)
                except Exception as e:
                    logger.warning(f"Shorts URL failed: {e}")
                    # Fallback to main channel if shorts URL fails
                    main_url = channel_url.replace('/shorts', '') if '/shorts' in channel_url else channel_url
                    logger.info(f"Trying main channel URL: {main_url}")
                    channel_info = ydl.extract_info(main_url, download=False)
                
                if not channel_info:
                    logger.error("Failed to get channel info")
                    return []
                
                # Handle different response structures
                entries = []
                if 'entries' in channel_info:
                    entries = channel_info.get('entries', [])
                elif isinstance(channel_info, list):
                    entries = channel_info
                elif 'playlist' in str(type(channel_info)).lower():
                    entries = channel_info.get('entries', [])
                else:
                    # Single video case
                    entries = [channel_info] if channel_info else []
                
                logger.info(f"Found {len(entries)} total videos, checking for shorts...")
                
                if not entries:
                    logger.warning("No entries found in channel")
                    return []
                
                # Filter for shorts (duration <= 60 seconds)
                shorts = []
                count = 0
                
                for entry in entries:
                    if not entry or count >= max_videos:
                        break
                    
                    try:
                        # Get video ID
                        video_id = entry.get('id')
                        if not video_id:
                            continue
                            
                        video_url = f"https://www.youtube.com/watch?v={video_id}"
                        
                        # Extract full video info to get duration
                        video_opts = shorts_opts.copy()
                        video_opts['extract_flat'] = False
                        
                        with YoutubeDL(video_opts) as video_ydl:
                            video_info = video_ydl.extract_info(video_url, download=False)
                        
                        if video_info:
                            duration = video_info.get('duration', 0)
                            title = video_info.get('title', 'Unknown')
                            
                            # For direct shorts URLs, include all videos (they should all be shorts)
                            # For regular channels, filter by duration
                            if '/shorts' in channel_url or (duration and duration <= 60):
                                shorts.append(video_info)
                                count += 1
                                logger.info(f"Found short #{count}: {title} ({duration}s)")
                            else:
                                logger.debug(f"Skipping long video: {title} ({duration}s)")
                                
                    except Exception as e:
                        logger.warning(f"Error processing video {entry.get('id')}: {e}")
                        continue
                
                logger.info(f"Found {len(shorts)} shorts in channel")
                return shorts
                
        except Exception as e:
            logger.error(f"Error extracting channel info: {e}")
            return []
    
    def is_short_video(self, info_dict):
        """Check if video is a YouTube Short (under 60 seconds)"""
        duration = info_dict.get('duration')
        if duration and duration <= 60:
            return None  # None means continue processing
        return "Video too long for shorts"  # Skip video
    
    def download_video(self, video_info):
        """Download a single video using multiple strategies"""
        
        # Multiple download strategies to bypass YouTube restrictions
        strategies = [
            # Strategy 1: Android client (most reliable)
            {
                'outtmpl': os.path.join(TEMP_DIR, '%(title)s_%(id)s.%(ext)s'),
                'format': 'best[height<=720][ext=mp4]/best[ext=mp4]/best[height<=720]/best',
                'extractor_args': {
                    'youtube': {
                        'player_client': ['android'],
                        'skip': ['hls'],
                    }
                },
                'http_headers': {
                    'User-Agent': 'com.google.android.youtube/19.29.37 (Linux; U; Android 11) gzip',
                },
                'quiet': False,
            },
            # Strategy 2: iOS client
            {
                'outtmpl': os.path.join(TEMP_DIR, '%(title)s_%(id)s.%(ext)s'),
                'format': 'best[height<=720][ext=mp4]/best[ext=mp4]/best[height<=720]/best',
                'extractor_args': {
                    'youtube': {
                        'player_client': ['ios'],
                        'skip': ['hls'],
                    }
                },
                'quiet': False,
            }
        ]
        
        for i, opts in enumerate(strategies, 1):
            try:
                logger.info(f"Trying download strategy {i} for video {video_info.get('id')}")
                
                # Add small delay between strategies
                if i > 1:
                    logger.info(f"Waiting {RATE_LIMIT_BETWEEN_STRATEGIES} seconds before trying strategy {i}...")
                    time.sleep(RATE_LIMIT_BETWEEN_STRATEGIES)
                
                # Clear temp files before attempt
                video_id = video_info['id']
                for file in os.listdir(TEMP_DIR):
                    if video_id in file:
                        os.remove(os.path.join(TEMP_DIR, file))
                
                with YoutubeDL(opts) as ydl:
                    ydl.download([video_info['webpage_url']])
                
                # Find the downloaded video file (not .mhtml)
                for file in os.listdir(TEMP_DIR):
                    if video_id in file and file.endswith(('.mp4', '.webm', '.mkv', '.m4v')):
                        logger.info(f"Successfully downloaded: {file}")
                        return os.path.join(TEMP_DIR, file)
                        
            except Exception as e:
                logger.warning(f"Strategy {i} failed: {e}")
                continue
                
        logger.error(f"All strategies failed for video {video_info.get('id')}")
        return None
    
    def upload_to_spaces(self, file_path, video_title, video_id):
        """Upload video to DigitalOcean Spaces with public access"""
        try:
            # Clean filename for S3
            safe_title = "".join(c for c in video_title if c.isalnum() or c in (' ', '-', '_')).rstrip()
            file_extension = os.path.splitext(file_path)[1]
            s3_key = f"youtubeVideos/{safe_title}_{video_id}{file_extension}"
            
            logger.info(f"Uploading {file_path} to {s3_key}")
            
            # Determine content type based on file extension
            content_type = 'video/mp4'
            if file_extension.lower() == '.webm':
                content_type = 'video/webm'
            elif file_extension.lower() == '.mkv':
                content_type = 'video/x-matroska'
            elif file_extension.lower() == '.mhtml':
                content_type = 'text/html'  # For storyboard files
            
            # Upload with public-read ACL
            self.s3_client.upload_file(
                file_path,
                Config.AWS_STORAGE_BUCKET_NAME,
                s3_key,
                ExtraArgs={
                    'ACL': 'public-read',
                    'ContentType': content_type
                }
            )
            
            # Generate public URL
            public_url = f"{Config.AWS_S3_ENDPOINT_URL}/{Config.AWS_STORAGE_BUCKET_NAME}/{s3_key}"
            
            logger.info(f"Upload successful: {public_url}")
            return public_url
            
        except Exception as e:
            logger.error(f"Error uploading to Spaces: {e}")
            return None
    
    def update_excel_tracker(self, video_data):
        """Update Excel file with video information"""
        try:
            # Try to load existing workbook or create new one
            if os.path.exists(EXCEL_FILENAME):
                workbook = load_workbook(EXCEL_FILENAME)
                worksheet = workbook.active
            else:
                workbook = Workbook()
                worksheet = workbook.active
                if worksheet is not None:
                    worksheet.title = "YouTube Videos"
                    
                    # Add headers
                    headers = [
                        "Video ID", "Title", "Public URL", "Duration (seconds)", 
                        "Upload Date", "Channel", "Original URL", "Download Date"
                    ]
                    for col, header in enumerate(headers, 1):
                        worksheet.cell(row=1, column=col, value=header)
            
            # Add new row
            if worksheet is not None:
                row = worksheet.max_row + 1
                worksheet.cell(row=row, column=1, value=video_data['id'])
                worksheet.cell(row=row, column=2, value=video_data['title'])
                worksheet.cell(row=row, column=3, value=video_data['public_url'])
                worksheet.cell(row=row, column=4, value=video_data['duration'])
                worksheet.cell(row=row, column=5, value=video_data['upload_date'])
                worksheet.cell(row=row, column=6, value=video_data['uploader'])
                worksheet.cell(row=row, column=7, value=video_data['webpage_url'])
                worksheet.cell(row=row, column=8, value=datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
                
                # Save workbook
                workbook.save(EXCEL_FILENAME)
                logger.info(f"Excel updated with video: {video_data['title']}")
            
        except Exception as e:
            logger.error(f"Error updating Excel: {e}")
    def cleanup_temp_file(self, file_path):
        """Remove temporary downloaded file"""
        try:
            if os.path.exists(file_path):
                os.remove(file_path)
                logger.info(f"Cleaned up temp file: {file_path}")
        except Exception as e:
            logger.error(f"Error cleaning up {file_path}: {e}")
    
    def process_channel(self, channel_url, max_videos=50):
        """Main process: download channel shorts and upload to Spaces"""
        logger.info("Starting YouTube channel shorts processing...")
        
        # Get channel shorts
        shorts = self.get_channel_shorts(channel_url, max_videos)
        
        if not shorts:
            logger.error("No shorts found to process")
            return
        
        processed_count = 0
        success_count = 0
        
        for video_info in shorts:
            try:
                processed_count += 1
                logger.info(f"Processing video {processed_count}/{len(shorts)}: {video_info.get('title', 'Unknown')}")
                
                # Add delay between requests (except for the first video)
                if processed_count > 1:
                    logger.info(f"Waiting {RATE_LIMIT_BETWEEN_VIDEOS} seconds before next download to avoid rate limiting...")
                    # Show countdown for better user experience
                    for remaining in range(RATE_LIMIT_BETWEEN_VIDEOS, 0, -10):
                        logger.info(f"Next download in {remaining} seconds...")
                        time.sleep(10)
                    logger.info("Resuming downloads...")
                
                # Download video
                downloaded_file = self.download_video(video_info)
                if not downloaded_file:
                    logger.error(f"Failed to download video: {video_info.get('title')}")
                    continue
                
                # Upload to Spaces
                public_url = self.upload_to_spaces(
                    downloaded_file, 
                    video_info.get('title', 'Unknown'),
                    video_info.get('id')
                )
                
                if public_url:
                    # Update Excel tracker
                    video_data = {
                        'id': video_info.get('id'),
                        'title': video_info.get('title'),
                        'public_url': public_url,
                        'duration': video_info.get('duration'),
                        'upload_date': video_info.get('upload_date'),
                        'uploader': video_info.get('uploader'),
                        'webpage_url': video_info.get('webpage_url')
                    }
                    
                    self.update_excel_tracker(video_data)
                    success_count += 1
                    
                    logger.info(f"Successfully processed: {video_info.get('title')}")
                else:
                    logger.error(f"Failed to upload: {video_info.get('title')}")
                
                # Clean up temporary file
                self.cleanup_temp_file(downloaded_file)
                
            except Exception as e:
                logger.error(f"Error processing video {video_info.get('title', 'Unknown')}: {e}")
                continue
        
        logger.info(f"Processing complete! Successfully processed {success_count}/{processed_count} videos")
        logger.info(f"Total processing time: approximately {processed_count} minutes (including wait times)")
        logger.info(f"Excel file saved as: {EXCEL_FILENAME}")

def main():
    if len(sys.argv) < 2:
        print("Usage: python main.py <youtube_channel_url> [max_videos]")
        print("Example: python main.py https://www.youtube.com/@channelname 25")
        sys.exit(1)
    
    channel_url = sys.argv[1]
    max_videos = int(sys.argv[2]) if len(sys.argv) > 2 else 50
    
    try:
        # Validate configuration
        Config.validate_config()
        
        # Create downloader and process channel
        downloader = YouTubeChannelDownloader()
        downloader.process_channel(channel_url, max_videos)
        
    except Exception as e:
        logger.error(f"Fatal error: {e}")
        sys.exit(1)

if __name__ == '__main__':
    main()
