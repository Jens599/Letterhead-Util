#!/usr/bin/env python3
"""
letterhead-util - A comprehensive utility for creating and integrating letterheads into documents.
"""

import argparse
import sys
from pathlib import Path

from .integrate_letterhead_cli import main as integrate_main
from .generate import main as generate_main
from .image_roi_selector import select_content_area


def create_parser() -> argparse.ArgumentParser:
    """Create the main argument parser with subcommands."""
    parser = argparse.ArgumentParser(
        prog="letterhead-util",
        description="A utility for creating and integrating letterheads into documents",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  %(prog)s integrate --html letterhead.html --docx document.docx --output result.pdf
  %(prog)s integrate --image letterhead.png --docx document.docx --output result.pdf
  %(prog)s generate --template service_charter --output document.docx
  %(prog)s select-roi letterhead.png
        """
    )
    
    subparsers = parser.add_subparsers(dest="command", help="Available commands")
    
    # Integrate command
    integrate_parser = subparsers.add_parser(
        "integrate",
        help="Merge letterhead with DOCX document",
        description="Merge a letterhead (HTML or image) with a DOCX document to create a final PDF"
    )
    integrate_group = integrate_parser.add_mutually_exclusive_group(required=True)
    integrate_group.add_argument(
        "--html",
        type=Path,
        help="Path to the HTML letterhead template"
    )
    integrate_group.add_argument(
        "--image", 
        type=Path,
        help="Path to the image letterhead (PNG, JPG, etc.)"
    )
    integrate_parser.add_argument(
        "--docx",
        type=Path,
        required=True,
        help="Path to the input DOCX file"
    )
    integrate_parser.add_argument(
        "--output",
        type=Path,
        required=True,
        help="Path to the final output PDF"
    )
    integrate_parser.add_argument(
        "--preview",
        action="store_true",
        help="Show preview before generating final PDF"
    )
    
    # Generate command
    generate_parser = subparsers.add_parser(
        "generate",
        help="Generate documents from templates",
        description="Generate documents from predefined templates"
    )
    generate_parser.add_argument(
        "--template",
        choices=["service_charter", "business_letter", "invoice"],
        default="service_charter",
        help="Template type to generate"
    )
    generate_parser.add_argument(
        "--data",
        type=Path,
        help="JSON file with template data (optional)"
    )
    generate_parser.add_argument(
        "--output",
        type=Path,
        required=True,
        help="Path to the output DOCX file"
    )
    generate_parser.add_argument(
        "--format",
        choices=["docx", "pdf"],
        default="docx",
        help="Output format"
    )
    
    # Select ROI command
    roi_parser = subparsers.add_parser(
        "select-roi",
        help="Select content area on image",
        description="Open GUI to select content area on an image for letterhead integration"
    )
    roi_parser.add_argument(
        "image",
        type=Path,
        help="Path to the image file"
    )
    roi_parser.add_argument(
        "--output",
        type=Path,
        help="Save ROI coordinates to file"
    )
    
    
    # Batch command
    batch_parser = subparsers.add_parser(
        "batch",
        help="Process multiple documents",
        description="Process multiple documents in batch mode"
    )
    batch_parser.add_argument(
        "--config",
        type=Path,
        required=True,
        help="JSON configuration file for batch processing"
    )
    batch_parser.add_argument(
        "--output-dir",
        type=Path,
        required=True,
        help="Directory for output files"
    )
    batch_parser.add_argument(
        "--parallel",
        type=int,
        default=1,
        help="Number of parallel processes"
    )
    
    return parser


def handle_integrate(args) -> int:
    """Handle the integrate subcommand."""
    # Prepare arguments for the existing integrate CLI
    sys_args = [
        "--docx", str(args.docx),
        "--output", str(args.output)
    ]
    
    if args.html:
        sys_args.extend(["--html", str(args.html)])
    elif args.image:
        sys_args.extend(["--image", str(args.image)])
    
    if args.preview:
        print("Preview functionality not yet implemented")
        # TODO: Add preview functionality
    
    # Temporarily replace sys.argv for the existing CLI
    original_argv = sys.argv
    sys.argv = ["integrate_letterhead_cli.py"] + sys_args
    
    try:
        return integrate_main()
    finally:
        sys.argv = original_argv


def handle_generate(args) -> int:
    """Handle the generate subcommand."""
    try:
        # TODO: Enhance generate.py to accept template type and data
        if args.template != "service_charter":
            print(f"Template '{args.template}' not yet implemented. Using service_charter.")
        
        # Temporarily replace sys.argv for the existing generate script
        original_argv = sys.argv
        sys.argv = ["generate.py"]
        
        try:
            generate_main()
            
            # Move/rename the output file if needed
            default_output = Path("service_charter_formatted.docx")
            if default_output.exists() and args.output != default_output:
                default_output.rename(args.output)
                
        finally:
            sys.argv = original_argv
            
        return 0
    except Exception as e:
        print(f"Error generating document: {e}", file=sys.stderr)
        return 1


def handle_select_roi(args) -> int:
    """Handle the select-roi subcommand."""
    try:
        roi = select_content_area(args.image)
        
        if roi is None:
            print("ROI selection cancelled", file=sys.stderr)
            return 1
            
        x1, y1, x2, y2 = roi
        print(f"Selected ROI: ({x1:.2f}, {y1:.2f}, {x2:.2f}, {y2:.2f})")
        
        if args.output:
            roi_data = {
                "image": str(args.image),
                "roi": roi,
                "width": x2 - x1,
                "height": y2 - y1
            }
            import json
            args.output.write_text(json.dumps(roi_data, indent=2))
            print(f"ROI data saved to {args.output}")
            
        return 0
    except Exception as e:
        print(f"Error selecting ROI: {e}", file=sys.stderr)
        return 1


def handle_batch(args) -> int:
    """Handle the batch subcommand."""
    print("Batch processing not yet implemented")
    # TODO: Implement batch processing
    return 1


def main() -> int:
    """Main entry point."""
    parser = create_parser()
    args = parser.parse_args()
    
    if not args.command:
        parser.print_help()
        return 1
    
    try:
        if args.command == "integrate":
            return handle_integrate(args)
        elif args.command == "generate":
            return handle_generate(args)
        elif args.command == "select-roi":
            return handle_select_roi(args)
        elif args.command == "batch":
            return handle_batch(args)
        else:
            print(f"Unknown command: {args.command}", file=sys.stderr)
            return 1
    except KeyboardInterrupt:
        print("\nOperation cancelled by user", file=sys.stderr)
        return 130
    except Exception as e:
        print(f"Unexpected error: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
