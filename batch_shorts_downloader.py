#!/usr/bin/env python3
"""
Batch YouTube Shorts Downloader
Processes a list of YouTube Shorts IDs with rate limiting and uploads to DigitalOcean Spaces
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

# Rate limiting settings
RATE_LIMIT_BETWEEN_VIDEOS = 60  # seconds between video downloads
RATE_LIMIT_BETWEEN_STRATEGIES = 10  # seconds between retry strategies

# Create temp directory
os.makedirs(TEMP_DIR, exist_ok=True)

class BatchShortsDownloader:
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

    def download_video_with_strategies(self, video_url, video_id):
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
            },
            # Strategy 3: Web client
            {
                'outtmpl': os.path.join(TEMP_DIR, '%(title)s_%(id)s.%(ext)s'),
                'format': 'best[height<=720][ext=mp4]/best[ext=mp4]/best[height<=720]/best',
                'extractor_args': {
                    'youtube': {
                        'player_client': ['web'],
                        'skip': ['hls'],
                    }
                },
                'quiet': False,
            }
        ]
        
        for i, opts in enumerate(strategies, 1):
            try:
                logger.info(f"Trying download strategy {i} for video {video_id}")
                
                # Add delay between strategies
                if i > 1:
                    logger.info(f"Waiting {RATE_LIMIT_BETWEEN_STRATEGIES} seconds before trying strategy {i}...")
                    time.sleep(RATE_LIMIT_BETWEEN_STRATEGIES)
                
                # Clear temp files before attempt
                for file in os.listdir(TEMP_DIR):
                    if video_id in file:
                        os.remove(os.path.join(TEMP_DIR, file))
                
                with YoutubeDL(opts) as ydl:
                    ydl.download([video_url])
                
                # Find the downloaded video file (not .mhtml)
                for file in os.listdir(TEMP_DIR):
                    if video_id in file and file.endswith(('.mp4', '.webm', '.mkv', '.m4v')):
                        logger.info(f"Successfully downloaded: {file}")
                        return os.path.join(TEMP_DIR, file)
                        
            except Exception as e:
                logger.warning(f"Strategy {i} failed: {e}")
                continue
                
        logger.error(f"All strategies failed for video {video_id}")
        return None

    def upload_to_spaces(self, file_path, video_title, video_id):
        """Upload video to DigitalOcean Spaces with public access"""
        try:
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

    def process_shorts_batch(self, shorts_ids):
        """Process a batch of YouTube Shorts IDs"""
        logger.info(f"Starting batch processing of {len(shorts_ids)} shorts...")
        logger.info(f"Estimated total time: {len(shorts_ids)} minutes (including rate limiting)")
        
        processed_count = 0
        success_count = 0
        failed_videos = []
        
        for i, shorts_id in enumerate(shorts_ids, 1):
            try:
                processed_count += 1
                video_url = f"https://www.youtube.com/shorts/{shorts_id}"
                
                logger.info(f"Processing video {i}/{len(shorts_ids)}: {shorts_id}")
                
                # Add delay between requests (except for the first video)
                if i > 1:
                    logger.info(f"Waiting {RATE_LIMIT_BETWEEN_VIDEOS} seconds before next download...")
                    # Show countdown for better user experience
                    for remaining in range(RATE_LIMIT_BETWEEN_VIDEOS, 0, -10):
                        logger.info(f"Next download in {remaining} seconds...")
                        time.sleep(10)
                    logger.info("Resuming downloads...")
                
                # Get video info first
                try:
                    with YoutubeDL({'quiet': True}) as ydl:
                        info = ydl.extract_info(video_url, download=False)
                except Exception as e:
                    logger.error(f"Failed to get info for {shorts_id}: {e}")
                    failed_videos.append(shorts_id)
                    continue
                
                if not info:
                    logger.error(f"No info found for {shorts_id}")
                    failed_videos.append(shorts_id)
                    continue
                
                # Download video
                downloaded_file = self.download_video_with_strategies(video_url, shorts_id)
                
                if not downloaded_file:
                    logger.error(f"Failed to download video: {shorts_id}")
                    failed_videos.append(shorts_id)
                    continue
                
                # Upload to Spaces
                public_url = self.upload_to_spaces(
                    downloaded_file, 
                    info.get('title', 'Unknown'),
                    shorts_id
                )
                
                if public_url:
                    # Update Excel tracker
                    video_data = {
                        'id': shorts_id,
                        'title': info.get('title'),
                        'public_url': public_url,
                        'duration': info.get('duration'),
                        'upload_date': info.get('upload_date'),
                        'uploader': info.get('uploader'),
                        'webpage_url': video_url
                    }
                    
                    self.update_excel_tracker(video_data)
                    success_count += 1
                    
                    logger.info(f"✅ Successfully processed: {info.get('title')} ({success_count}/{len(shorts_ids)})")
                else:
                    logger.error(f"❌ Failed to upload: {shorts_id}")
                    failed_videos.append(shorts_id)
                
                # Clean up temporary file
                self.cleanup_temp_file(downloaded_file)
                
            except Exception as e:
                logger.error(f"Error processing video {shorts_id}: {e}")
                failed_videos.append(shorts_id)
                continue
        
        # Final summary
        logger.info("="*60)
        logger.info("BATCH PROCESSING COMPLETE!")
        logger.info(f"✅ Successfully processed: {success_count}/{len(shorts_ids)} videos")
        logger.info(f"❌ Failed: {len(failed_videos)} videos")
        logger.info(f"📊 Excel file saved as: {EXCEL_FILENAME}")
        
        if failed_videos:
            logger.info("Failed video IDs:")
            for failed_id in failed_videos:
                logger.info(f"  - {failed_id}")
        
        logger.info("="*60)

def main():
    # List of YouTube Shorts IDs
    shorts_ids = [
        "zBez6ktl2wg", "DM0yPYf2x94", "CfjNsEUVW_E", "3gnFwv7InpY", "V8INo816MMc",
        "PEMH3oOooQM", "mF88POWKn4o", "wz15jAIkFuY", "Qi3hx9y_2Jc", "dBXqPBNdcMg",
        "tCJVKArqjNI", "RwOZ-svJ71w", "w__xBUPjIf8", "EosG1Pgz3GI", "hEcNbmboooU",
        "2Is1X3mk8Ek", "2SXSGyQqrsA", "CD4mXVYY1Ho", "f3n_rfDeeVs", "T2lQM7m6ARY",
        "7-6K5ZPRvYU", "IZaAInsWWSE", "J4kAIrQCa2E", "vUGs9dIRLv4", "fQpYkwk3hM4",
        "RUn9BbeL_3g", "IcffXinsCHE", "Mf1Zp8v_J_Q", "k8C07arNZvg", "Vty5ypM6-SM",
        "Ga5NWLYI-Jg", "od7XHXzKdlI", "FQoYl3b-yBM", "iEGrt64vfZo", "GrIzQZleAhE",
        "BsF8D2ngaSU", "Pc6VtIqyKYo", "gR9HlPbwTo0", "VK3m0LSWqkA", "Lj53ZQUYt1Q",
        "TkTsY2qme8s", "oeUixF-tPkI", "mOVl4D_-Q2w", "njf2WR3kogI", "v3892WZTdgI",
        "9kVtG1vjaFA", "u2Qq5gHl_f8", "pemsKVVaYw4", "FCSh5d6aj4M", "gz36-WDKv8g",
        "AcEeeLwb1Xs", "ChhZgaFWjZo", "hCFEZyWfw0w", "XHM4m0qT3ws", "JJZAHgU4AQU",
        "huDZctfmSwg", "9UvWo1Eiabs", "lA9vIWa9Tew", "tVXIuW9iQN4", "NfSy16dcvtQ",
        "KHTzh0ngMLc", "wpXG_6euQ_I", "uiIh_6JSf6A", "8G3BRlqp5-o", "-jTWS4bMLkA",
        "x3RYb88MGac", "umxNYiZ-8_0", "Ocd4STxU4MM", "ml6buoLxOP0", "vznh3sl5B6o",
        "pP65wF7RgDw", "DgBCM0Xl2bw", "VzHL81btDxg", "0be9XueRWso", "B5e8R1PtvvA",
        "F1y7njIouB4", "dMXFWQp7W3Y", "-lzaHxWfwkQ", "wJs0WUkhYOw", "8NxPQIyx51g",
        "8L5Mjkxufhc", "vj67uvHN9k8", "jb5lYyYewlg", "zOVWesN06gc", "V8hYugcgUeI",
        "-oExtLq3pOs", "WtNMEhRLR5w", "6rrbsmUaFsg", "m559gAal-xM", "alRqnkfvpBI",
        "G98upQpyR-k", "fabs6QBCzuI", "jHNG99EC5hY", "KnfiG0UrFHQ", "FHsf2piIMj0",
        "vDsSUSsYEag", "z_3yT0VucgE", "Y1nnfQ1oPUw", "EFN_U0QvJOM", "QN-8yCREujQ",
        "xkKEylPC7tQ", "4PcBS7UooZI", "k8mKax2tpag", "G1c_yGhcm1U", "BS_XDSuE6mQ",
        "bgxTqh8zMLw", "ePzAvFurG_Y", "Q7o6a5qPwMI", "6qOmrqSzWug", "KjiLGVeiUQE",
        "vmImbVd0Oiw", "maGPuqGhlrU", "--Y_lIcn8dY", "DrfnOUdYyA0", "Z8Wj9_nxoFo",
        "Z5hQzmcsFgk", "llZME6z7RxM", "l_BLktAOxg0", "cEeJQCDUP3I", "ybEUNzQIo-Y",
        "eRe2QM_riPQ", "7t59nhgzXYY", "ssBVpZErKns", "ng92RW33Y2E", "RdJV8LAMu3Q",
        "YxNmnCScLpY", "qqHSipZzJfc", "O828IEsJOJc", "wMM-Xm9xnV0", "VdsUw9GOgBY",
        "OhfkAT4XRPU", "fJoC6gz0a1Q", "EkhBm9LTbjk", "TuKjprBq448", "B_WY6PkTEoQ",
        "G7ExSex2zpI", "OQS7YiS8DSI", "aylnzLgb-II", "lj4Sim2bs7I", "d8fsT4mQyxk",
        "vbVCzvSi2NY", "a6V5Achqtp0", "oO_-LgUIauU", "8SBFP5oXOTA", "s52EpTr5e4c",
        "ESbfVzjyoOk", "koINBvqMPB4", "s31zQnm1jTQ", "MTzJgI9vtGs", "Agmy5xPBYgs",
        "Hn75nhpl4nE", "SUN7UpBohSI", "8ACxTvmMCnU", "oJMVY-Sr6OA", "CODxIxZerWk",
        "QdSnnXebOXA", "-erO5ifzQ_g", "Cghn7UNHNxk", "rmhrWiL0xsY", "bmQKSwLUqU8",
        "E9mIsQ7F9RM", "5TX8YID3vuo", "Pw_9JmEYeE8", "UlkbeS0amXI", "39Rl0dzjoJU",
        "7lBcgTZWVCk", "aQoaxpK2fMk", "iYq7wuBxO3U", "aqWrXJcvI5w", "PT3tdInvv3I",
        "B_p7ZNPKVcw", "5FYP3wHntU8", "H1oQr-Jajh0", "PyY3g4tO2uo", "V3wjxUYKhjo",
        "auF85VSAsKU", "AyIXKYIpT1M", "DRJ0a_SC49M", "3u5UB8ph0v0", "nDNbxRPV0OE",
        "Emt2H5dGzC0", "aurS6If10gw", "td47akFQrsQ", "iaKzvOB7KQM", "2X3UKtrFTbQ",
        "SeKiFhuByac", "eNgblKiMWfc", "OQetyyrTHcM", "3IfQcyFYkGE", "45b71b_FGJM",
        "ICsi5sxA3uI", "VJHUaCvvyaY", "R9102ZYJMog", "r35CK1pUnHc", "_kfGH1WjMgY",
        "s-F-_A_mJW0", "dVC3zg9hPjk", "TBl8L7GaUDE", "dwVjYTHFar0", "ATK9d_o4qeY",
        "-CbWCMLECt0", "gn613ziyXRw", "t5zedK1s4q4", "jL83Cy9pLS4", "aOW2DfwsAx8",
        "m77L-WPSXFk", "jc-6kPY0W_c", "03QMfWePbDU", "gJi4PMGMoKI", "ooZBAlSOt08",
        "_mRWZeEN_X8", "2Jl6CCGBjL0", "_a771GNr58g", "nUuGKFRP2cA", "1AdUoqWYJK0",
        "mhkKeQ5WMc0", "Ib08JwEA8KA", "UhxLHR0D4DY", "vNwyRnYtzUo", "Nf0xeB7LJOY",
        "XjPuPsTMmk8", "XLepJOREFcI", "ZZEFaPmCnc0", "TpnOd7Idnwo", "n56r5NLM0SE",
        "vMJxoYgT350", "F4duNLL93xg", "C3vUTwzMwF0", "J15uLgfXsow", "owosLj6__sY",
        "1qD_i3W5owM", "W6UHb7Bqkso", "VSO1aowUaco", "fKJtWtQgCTI", "UTzwAKMOa5w",
        "7cawyhouGvI", "DcoQVgwINEA", "EFZjBoxElIU", "9ZUgxtDLYd8", "EUx2uf3ngDI",
        "zmPX5bOmXQc", "hrlXzi_XQm0", "thyr-Bajg0M", "OlqmATPvNHc", "AbjvjaXkncg",
        "wPoJH_2Q1Ck", "M10A8bJgGwI", "RAUg9TSRQ_Q"
    ]
    
    # Remove duplicates while preserving order
    unique_shorts_ids = []
    seen = set()
    for shorts_id in shorts_ids:
        if shorts_id not in seen:
            unique_shorts_ids.append(shorts_id)
            seen.add(shorts_id)
    
    logger.info(f"Found {len(shorts_ids)} total IDs, {len(unique_shorts_ids)} unique IDs")
    
    # Ask user for confirmation
    if len(unique_shorts_ids) > 10:
        print(f"⚠️  You are about to download {len(unique_shorts_ids)} videos.")
        print(f"⏱️  Estimated time: ~{len(unique_shorts_ids)} minutes (with rate limiting)")
        print(f"💾 Videos will be uploaded to: https://fra1.digitaloceanspaces.com/cekfisi/youtubeVideos/")
        
        confirm = input("Continue? (y/N): ").lower().strip()
        if confirm != 'y':
            print("Cancelled by user.")
            sys.exit(0)
    
    try:
        # Validate configuration
        Config.validate_config()
        
        # Create downloader and process batch
        downloader = BatchShortsDownloader()
        downloader.process_shorts_batch(unique_shorts_ids)
        
    except Exception as e:
        logger.error(f"Fatal error: {e}")
        sys.exit(1)

if __name__ == '__main__':
    main()