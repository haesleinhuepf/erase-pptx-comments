# Erase PowerPoint Comments

A Python script to recursively remove all comments / speaker notes from PowerPoint (.pptx) files in a directory.

## Features

- Recursively scans directories for .pptx files
- Removes all comments / speaker notes from all slides
- Saves files back with the same name
- Simple command-line interface

## Installation

Install the required dependencies:

```bash
pip install -r requirements.txt
```

## Usage

Run the script with a target directory:

```bash
python erase_comments.py <directory>
```

### Example

```bash
python erase_comments.py ./presentations
```

This will process all .pptx files in the `presentations` directory and its subdirectories.

## Requirements

- Python 3.6+
- python-pptx

## License

BSD 3-Clause License - see [LICENSE](LICENSE) file for details.

Copyright (c) 2025, Robert Haase, ScaDS.AI, Uni Leipzig

## Author

Robert Haase  
ScaDS.AI, Uni Leipzig
