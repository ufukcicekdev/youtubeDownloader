#!/usr/bin/env python3
"""
Advanced YouTube downloader with multiple strategies to get actual MP4 files
"""

import os
import sys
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

# Create temp directory
os.makedirs(TEMP_DIR, exist_ok=True)

def try_download_strategies(video_url):
    """Try multiple download strategies to get actual video files"""
    
    strategies = [
        # Strategy 1: iOS client with specific headers
        {
            'outtmpl': os.path.join(TEMP_DIR, '%(title)s_%(id)s.%(ext)s'),
            'format': 'best[height<=720][ext=mp4]/best[ext=mp4]/best[height<=720]/best',
            'extractor_args': {
                'youtube': {
                    'player_client': ['ios'],
                    'skip': ['hls'],
                }
            },
            'http_headers': {
                'User-Agent': 'com.google.ios.youtube/19.29.1 (iPhone16,2; U; CPU iOS 17_5_1 like Mac OS X;)',
                'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
                'Accept-Language': 'en-us,en;q=0.5',
                'Sec-Fetch-Mode': 'navigate',
            },
            'quiet': False,
        },
        
        # Strategy 2: Android client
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
        
        # Strategy 3: Web client with specific user agent
        {
            'outtmpl': os.path.join(TEMP_DIR, '%(title)s_%(id)s.%(ext)s'),
            'format': 'best[height<=720][ext=mp4]/best[ext=mp4]/best[height<=720]/best',
            'extractor_args': {
                'youtube': {
                    'player_client': ['web'],
                    'skip': ['hls'],
                }
            },
            'http_headers': {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
                'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8',
                'Accept-Language': 'en-US,en;q=0.5',
                'DNT': '1',
                'Upgrade-Insecure-Requests': '1',
            },
            'quiet': False,
        },
        
        # Strategy 4: TV embedded client
        {
            'outtmpl': os.path.join(TEMP_DIR, '%(title)s_%(id)s.%(ext)s'),
            'format': 'best[height<=720][ext=mp4]/best[ext=mp4]/best[height<=720]/best',
            'extractor_args': {
                'youtube': {
                    'player_client': ['tv_embedded'],
                    'skip': ['hls'],
                }
            },
            'quiet': False,
        }
    ]
    
    for i, opts in enumerate(strategies, 1):
        try:
            logger.info(f"Trying strategy {i}: {opts['extractor_args']['youtube']['player_client'][0]} client")
            
            # Add delay between strategies to be respectful
            if i > 1:
                logger.info(f"Waiting 15 seconds before trying strategy {i}...")
                time.sleep(15)
            
            # Clear temp directory before each attempt
            for file in os.listdir(TEMP_DIR):
                if file.endswith(('.mp4', '.webm', '.mkv', '.m4v', '.mhtml')):
                    os.remove(os.path.join(TEMP_DIR, file))
            
            with YoutubeDL(opts) as ydl:
                ydl.download([video_url])
            
            # Check for successful video download
            video_files = []
            for file in os.listdir(TEMP_DIR):
                if file.endswith(('.mp4', '.webm', '.mkv', '.m4v')) and not file.endswith('.mhtml'):
                    video_files.append(file)
            
            if video_files:
                logger.info(f"SUCCESS! Strategy {i} downloaded: {video_files[0]}")
                return os.path.join(TEMP_DIR, video_files[0])
            else:
                logger.warning(f"Strategy {i} failed - no video file found")
                
        except Exception as e:
            logger.warning(f"Strategy {i} error: {e}")
            
        # Wait between attempts (increased for better rate limiting)
        if i < len(strategies):
            time.sleep(10)  # Wait 10 seconds between attempts
    
    logger.error("All strategies failed to download video")
    return None

def upload_to_spaces(file_path, video_title, video_id):
    """Upload video to DigitalOcean Spaces"""
    try:
        s3_client = boto3.client(
            's3',
            region_name=Config.AWS_S3_REGION_NAME,
            endpoint_url=Config.AWS_S3_ENDPOINT_URL,
            aws_access_key_id=Config.AWS_ACCESS_KEY_ID,
            aws_secret_access_key=Config.AWS_SECRET_ACCESS_KEY,
            config=BotoConfig(signature_version='s3v4')
        )
        
        # Clean filename for S3
        safe_title = "".join(c for c in video_title if c.isalnum() or c in (' ', '-', '_')).rstrip()
        file_extension = os.path.splitext(file_path)[1]
        s3_key = f"youtubeVideos/{safe_title}_{video_id}{file_extension}"
        
        logger.info(f"Uploading {file_path} to {s3_key}")
        
        # Determine content type
        content_type = 'video/mp4'
        if file_extension.lower() == '.webm':
            content_type = 'video/webm'
        elif file_extension.lower() in ['.mkv', '.m4v']:
            content_type = 'video/x-matroska'
        
        s3_client.upload_file(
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

def update_excel(video_data):
    """Update Excel file with video information"""
    try:
        if os.path.exists(EXCEL_FILENAME):
            workbook = load_workbook(EXCEL_FILENAME)
            worksheet = workbook.active
        else:
            workbook = Workbook()
            worksheet = workbook.active
            if worksheet is not None:
                worksheet.title = "YouTube Videos"
                
                headers = [
                    "Video ID", "Title", "Public URL", "Duration (seconds)", 
                    "Upload Date", "Channel", "Original URL", "Download Date"
                ]
                for col, header in enumerate(headers, 1):
                    worksheet.cell(row=1, column=col, value=header)
        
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
            
            workbook.save(EXCEL_FILENAME)
            logger.info(f"Excel updated with video: {video_data['title']}")
        
    except Exception as e:
        logger.error(f"Error updating Excel: {e}")

def main():
    if len(sys.argv) < 2:
        print("Usage: python advanced_downloader.py <youtube_video_url>")
        print("Example: python advanced_downloader.py https://www.youtube.com/shorts/2SXSGyQqrsA")
        sys.exit(1)
    
    video_url = sys.argv[1]
    
    try:
        logger.info(f"Starting advanced download for: {video_url}")
        
        # Try to download with multiple strategies
        downloaded_file = try_download_strategies(video_url)
        
        if not downloaded_file:
            logger.error("Failed to download video with all strategies")
            sys.exit(1)
        
        # Get video info for metadata
        with YoutubeDL({'quiet': True}) as ydl:
            info = ydl.extract_info(video_url, download=False)
        
        if not info:
            logger.error("Failed to get video info")
            sys.exit(1)
        
        # Upload to Spaces
        public_url = upload_to_spaces(
            downloaded_file,
            info.get('title', 'Unknown'),
            info.get('id')
        )
        
        if public_url:
            # Update Excel tracker
            video_data = {
                'id': info.get('id'),
                'title': info.get('title'),
                'public_url': public_url,
                'duration': info.get('duration'),
                'upload_date': info.get('upload_date'),
                'uploader': info.get('uploader'),
                'webpage_url': video_url
            }
            
            update_excel(video_data)
            logger.info("SUCCESS! Video downloaded, uploaded, and tracked in Excel!")
        else:
            logger.error("Failed to upload to Spaces")
        
        # Clean up
        if os.path.exists(downloaded_file):
            os.remove(downloaded_file)
            
    except Exception as e:
        logger.error(f"Fatal error: {e}")
        sys.exit(1)

if __name__ == '__main__':
    main()