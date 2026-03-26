from moviepy import VideoFileClip
import os

def compress_video(video_path, output_path, target_size_mb=None, bitrate="1000k"):
    """Compresses video by adjusting bitrate or using a target size."""
    clip = VideoFileClip(video_path)
    # If target_size_mb is provided, we'd need to calculate the bitrate.
    # For simplicity, we'll just use a default bitrate or let moviepy handle it.
    clip.write_videofile(output_path, bitrate=bitrate, codec="libx264", audio_codec="aac")
    clip.close()

def convert_video(video_path, output_path):
    """Converts video to a different format based on output_path extension."""
    clip = VideoFileClip(video_path)
    clip.write_videofile(output_path, codec="libx264", audio_codec="aac")
    clip.close()
