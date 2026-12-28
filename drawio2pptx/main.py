"""
CLI entry point

Converts draw.io files to PowerPoint presentations
"""
import sys
import argparse
from pathlib import Path

from drawio2pptx.config import ConversionConfig
from drawio2pptx.converter import NoDiagramError, create_presentation
from drawio2pptx.logger import ConversionLogger
from drawio2pptx.media.image_utils import (
    clear_image_cache,
    get_image_cache_stats,
    reset_image_cache_stats,
)


def main():
    """Main function"""
    parser = argparse.ArgumentParser(
        description='Convert draw.io files to PowerPoint presentations',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  drawio2pptx input.drawio output.pptx
  drawio2pptx input.drawio output.pptx --no-cache
  drawio2pptx input.drawio output.pptx --image-dir ./images
  drawio2pptx input.drawio output.pptx --clear-cache
  drawio2pptx --clear-cache
        """
    )
    parser.add_argument('input', nargs='?', type=str, help='Path to input draw.io file')
    parser.add_argument('output', nargs='?', type=str, help='Path to output PowerPoint file')
    parser.set_defaults(image_cache=True)
    parser.add_argument(
        '--cache',
        dest='image_cache',
        action='store_true',
        help='Enable local image cache for URL image fetch and SVG->PNG results (default: enabled)',
    )
    parser.add_argument(
        '--no-cache',
        dest='image_cache',
        action='store_false',
        help='Disable local image cache',
    )
    parser.add_argument(
        '--cache-dir',
        dest='image_cache_dir',
        type=str,
        default=None,
        help='Directory for local image cache (default: ~/.cache/drawio2pptx/images)',
    )
    parser.add_argument(
        '--image-dir',
        type=str,
        default=None,
        help='Folder of local images that may be read (default: local images are left out)',
    )
    parser.add_argument(
        '--no-web-images',
        dest='web_images',
        action='store_false',
        help='Leave out images that would be loaded from the web, for diagrams that you do not trust',
    )
    parser.add_argument(
        '--clear-cache',
        dest='clear_image_cache',
        action='store_true',
        help='Clear local image cache before conversion starts',
    )
    
    args = parser.parse_args()
    
    if args.clear_image_cache and not args.input and not args.output:
        config = ConversionConfig()
        if args.image_cache_dir:
            config.image_cache_dir = args.image_cache_dir
        clear_image_cache(config.image_cache_dir)
        print(f"Cleared image cache: {config.image_cache_dir}")
        return

    if not args.input or not args.output:
        parser.error("the following arguments are required: input, output")

    if args.image_dir and not Path(args.image_dir).expanduser().is_dir():
        parser.error(f"folder of images not found: {args.image_dir}")

    input_path = Path(args.input)
    output_path = Path(args.output)
    
    if not input_path.exists():
        print(f"Input file not found: {input_path}")
        sys.exit(1)
    
    print(f"Parsing: {input_path}")
    
    try:
        # Create conversion configuration (default: 192 DPI, auto-calculated for minimum 100px short edge)
        config = ConversionConfig()
        config.image_cache_enabled = bool(args.image_cache)
        if args.image_cache_dir:
            config.image_cache_dir = args.image_cache_dir
        config.image_dir = args.image_dir
        config.web_images = args.web_images
        if args.clear_image_cache:
            clear_image_cache(config.image_cache_dir)
            print(f"Cleared image cache: {config.image_cache_dir}")
        
        # Create logger with config
        logger = ConversionLogger(config=config)
        reset_image_cache_stats()
        
        presentation = create_presentation(input_path, config, logger)
        presentation.save(output_path)
        print(f"Saved {output_path} ({len(presentation.slides)} slides)")
        if config.image_cache_enabled:
            stats = get_image_cache_stats()
            hits = int(stats.get("hits", 0))
            misses = int(stats.get("misses", 0))
            writes = int(stats.get("writes", 0))
            if hits > 0 or misses > 0 or writes > 0:
                logger.info(
                    "Image cache stats: "
                    f"hits={hits}, misses={misses}, writes={writes}"
                )

        # Display warnings
        warnings = logger.get_warnings()
        if warnings:
            print(f"\nWarnings ({len(warnings)}):")
            for warning in warnings:
                print(f"  - {warning.message}")

    except NoDiagramError as e:
        print(e)
        sys.exit(1)
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
