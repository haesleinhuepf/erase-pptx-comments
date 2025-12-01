#!/usr/bin/env python
"""
Script to recursively remove speaker notes from PowerPoint (.pptx) files.

This script traverses a directory tree, finds all .pptx files,
removes all speaker notes from all slides, and saves the files back.
"""

import os
import sys
from pathlib import Path
from pptx import Presentation


def remove_comments_from_pptx(pptx_path):
    """
    Remove all speaker notes from a PowerPoint file.
    
    Args:
        pptx_path: Path to the .pptx file
        
    Returns:
        int: Number of slides with notes removed, or -1 if error occurred
    """
    try:
        # Load the presentation
        prs = Presentation(pptx_path)
        
        notes_removed = 0
        
        # Iterate through all slides
        for slide in prs.slides:
            # Check if slide has notes
            if slide.has_notes_slide:
                notes_slide = slide.notes_slide
                text_frame = notes_slide.notes_text_frame
                
                # Check if there's any text in the notes
                if text_frame.text.strip():
                    notes_removed += 1
                    # Clear all text from the notes
                    text_frame.clear()
        
        # Save the presentation back to the same file
        prs.save(pptx_path)
        return notes_removed
    
    except Exception as e:
        print(f"Error processing {pptx_path}: {e}")
        return -1


def process_directory(directory):
    """
    Recursively process all .pptx files in a directory.
    
    Args:
        directory: Path to the directory to process
    """
    directory_path = Path(directory)
    
    if not directory_path.exists():
        print(f"Error: Directory '{directory}' does not exist.")
        return
    
    if not directory_path.is_dir():
        print(f"Error: '{directory}' is not a directory.")
        return
    
    # Find all .pptx files recursively
    pptx_files = list(directory_path.rglob("*.pptx"))
    
    if not pptx_files:
        print(f"No .pptx files found in '{directory}'")
        return
    
    print(f"Found {len(pptx_files)} .pptx file(s)")
    
    # Process each file
    success_count = 0
    total_notes_removed = 0
    
    for pptx_file in pptx_files:
        print(f"Processing: {pptx_file}")
        notes_removed = remove_comments_from_pptx(pptx_file)
        
        if notes_removed >= 0:
            if notes_removed > 0:
                print(f"  ✓ Removed notes from {notes_removed} slide(s)")
            else:
                print(f"  ✓ No notes found")
            success_count += 1
            total_notes_removed += notes_removed
        else:
            print(f"  ✗ Failed to process")
    
    print(f"\nProcessed {success_count}/{len(pptx_files)} files successfully")
    print(f"Total slides with notes removed: {total_notes_removed}")


def main():
    """Main entry point."""
    if len(sys.argv) < 2:
        print("Usage: python erase_comments.py <directory>")
        print("\nExample:")
        print("  python erase_comments.py ./presentations")
        sys.exit(1)
    
    directory = sys.argv[1]
    process_directory(directory)


if __name__ == "__main__":
    main()
