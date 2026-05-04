#!/usr/bin/env python3
"""
image_roi_selector.py

GUI module for selecting a region of interest (ROI) on an image.
Used to define the content area when using an image as a letterhead.
"""

import tkinter as tk
from pathlib import Path
from tkinter import messagebox
from typing import Optional, Tuple

from PIL import Image, ImageTk

# A4 in points
A4_WIDTH_PT = 595.2756
A4_HEIGHT_PT = 841.8898
MM_TO_PT = 72.0 / 25.4


class ImageRoiSelector:
    """GUI for selecting a content region on an image."""

    def __init__(self, image_path: Path):
        self.image_path = image_path
        self.root = tk.Tk()
        self.root.title(f"Select Content Area - {image_path.name}")
        self.root.geometry("800x600")

        # Load image
        self.image = Image.open(image_path)
        self.original_width, self.original_height = self.image.size

        # Calculate scale to fit window
        self.scale_factor = 1.0
        self.display_image = self.image
        self.photo = None

        # ROI coordinates (in original image pixels)
        self.roi: Optional[Tuple[float, float, float, float]] = None  # (x1, y1, x2, y2)

        # Drawing state
        self.rect_id = None
        self.start_x = None
        self.start_y = None

        self.setup_ui()
        self.root.mainloop()

    def setup_ui(self):
        """Setup the GUI components."""
        # Instructions
        instruction_frame = tk.Frame(self.root, pady=10)
        instruction_frame.pack(side=tk.TOP, fill=tk.X)

        instructions = (
            "Click and drag to select the area where document content should be inserted. "
            "Press 'Confirm' when done or 'Cancel' to abort."
        )
        tk.Label(instruction_frame, text=instructions, wraplength=700).pack()

        # Canvas for image
        self.canvas_frame = tk.Frame(self.root)
        self.canvas_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.canvas = tk.Canvas(self.canvas_frame, bg="gray")
        self.canvas.pack(fill=tk.BOTH, expand=True)

        # Bind mouse events
        self.canvas.bind("<ButtonPress-1>", self.on_button_press)
        self.canvas.bind("<B1-Motion>", self.on_mouse_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_button_release)
        self.canvas.bind("<Configure>", self.on_canvas_configure)

        # Buttons
        button_frame = tk.Frame(self.root, pady=10)
        button_frame.pack(side=tk.BOTTOM, fill=tk.X)

        tk.Button(button_frame, text="Confirm", command=self.on_confirm, width=15).pack(
            side=tk.LEFT, padx=20
        )
        tk.Button(button_frame, text="Cancel", command=self.on_cancel, width=15).pack(
            side=tk.RIGHT, padx=20
        )

        # Load and display image
        self.load_image()

    def load_image(self):
        """Load and display the image, scaled to fit the canvas."""
        canvas_width = self.canvas.winfo_width()
        canvas_height = self.canvas.winfo_height()

        if canvas_width > 1 and canvas_height > 1:
            # Calculate scale to fit canvas while maintaining aspect ratio
            scale_x = canvas_width / self.original_width
            scale_y = canvas_height / self.original_height
            self.scale_factor = min(scale_x, scale_y) * 0.9  # 90% to leave some margin

            new_width = int(self.original_width * self.scale_factor)
            new_height = int(self.original_height * self.scale_factor)

            self.display_image = self.image.resize(
                (new_width, new_height), Image.Resampling.LANCZOS
            )
            self.photo = ImageTk.PhotoImage(self.display_image)

            # Clear and redraw
            self.canvas.delete("all")
            self.canvas.create_image(
                canvas_width // 2,
                canvas_height // 2,
                anchor=tk.CENTER,
                image=self.photo,
            )

            # Store the image position for coordinate conversion
            self.image_x = (canvas_width - new_width) // 2
            self.image_y = (canvas_height - new_height) // 2

    def on_canvas_configure(self, event):
        """Handle canvas resize event."""
        self.load_image()

    def canvas_to_image_coords(
        self, canvas_x: float, canvas_y: float
    ) -> Tuple[float, float]:
        """Convert canvas coordinates to original image coordinates."""
        image_x = (canvas_x - self.image_x) / self.scale_factor
        image_y = (canvas_y - self.image_y) / self.scale_factor
        return image_x, image_y

    def on_button_press(self, event):
        """Handle mouse button press - start drawing rectangle."""
        self.start_x = event.x
        self.start_y = event.y

        # Delete any previous rectangle
        if self.rect_id:
            self.canvas.delete(self.rect_id)
        self.rect_id = None

    def on_mouse_drag(self, event):
        """Handle mouse drag - update rectangle."""
        if self.start_x is None or self.start_y is None:
            return

        current_x = event.x
        current_y = event.y

        # Redraw rectangle
        if self.rect_id:
            self.canvas.delete(self.rect_id)
        self.rect_id = self.canvas.create_rectangle(
            self.start_x,
            self.start_y,
            current_x,
            current_y,
            outline="red",
            width=2,
            dash=(5, 5),
        )

    def on_button_release(self, event):
        """Handle mouse button release - finalize rectangle."""
        if self.start_x is None or self.start_y is None:
            return

        end_x = event.x
        end_y = event.y

        # Convert to image coordinates
        x1, y1 = self.canvas_to_image_coords(self.start_x, self.start_y)
        x2, y2 = self.canvas_to_image_coords(end_x, end_y)

        # Clamp to image boundaries
        x1 = max(0, min(x1, self.original_width))
        x2 = max(0, min(x2, self.original_width))
        y1 = max(0, min(y1, self.original_height))
        y2 = max(0, min(y2, self.original_height))

        # Ensure proper ordering (x1 < x2, y1 < y2)
        self.roi = (min(x1, x2), min(y1, y2), max(x1, x2), max(y1, y2))

        # Draw solid rectangle to indicate selection is complete
        if self.rect_id:
            self.canvas.delete(self.rect_id)
        self.rect_id = self.canvas.create_rectangle(
            self.start_x, self.start_y, end_x, end_y, outline="green", width=3
        )

    def on_confirm(self):
        """Handle confirm button - close window and return ROI."""
        if self.roi is None:
            messagebox.showwarning("No Selection", "Please select an area first.")
            return

        x1, y1, x2, y2 = self.roi
        width = x2 - x1
        height = y2 - y1

        if width < 10 or height < 10:
            messagebox.showwarning("Invalid Selection", "Selected area is too small.")
            return

        self.root.quit()

    def on_cancel(self):
        """Handle cancel button - close without selection."""
        self.roi = None
        self.root.quit()

    def get_roi(self) -> Optional[Tuple[float, float, float, float]]:
        """Return the selected ROI in original image pixels."""
        return self.roi


def select_content_area(
    image_path: Path,
) -> Optional[Tuple[float, float, float, float]]:
    """
    Open GUI to select content area on an image.

    Returns:
        Tuple of (x1, y1, x2, y2) in original image pixels, or None if cancelled.
    """
    selector = ImageRoiSelector(image_path)
    return selector.get_roi()


def roi_to_content_box(
    roi: Tuple[float, float, float, float],
    image_width_px: float,
    image_height_px: float,
) -> Tuple[float, float, float, float]:
    """
    Convert ROI from image pixels to PDF points for ContentBox.
    Assumes the image will be resized to A4 dimensions (2480x3508 pixels at 300 DPI).

    Args:
        roi: (x1, y1, x2, y2) in image pixels (top-left origin)
        image_width_px: Width of the original image in pixels
        image_height_px: Height of the original image in pixels

    Returns:
        Tuple of (left_pt, bottom_pt, width_pt, height_pt) for ContentBox
    """
    x1, y1, x2, y2 = roi

    # A4 dimensions at 300 DPI
    a4_width_px = int(A4_WIDTH_PT * 300 / 72)  # 2480 pixels
    a4_height_px = int(A4_HEIGHT_PT * 300 / 72)  # 3508 pixels

    # Scale ROI from original image dimensions to A4 dimensions
    scale_x = a4_width_px / image_width_px
    scale_y = a4_height_px / image_height_px

    scaled_x1 = x1 * scale_x
    scaled_y1 = y1 * scale_y
    scaled_x2 = x2 * scale_x
    scaled_y2 = y2 * scale_y

    # Convert from A4 pixels to PDF points (72 points per inch, 300 DPI)
    points_per_pixel = 72.0 / 300.0

    # Convert ROI corners to PDF points
    left_pt = scaled_x1 * points_per_pixel
    right_pt = scaled_x2 * points_per_pixel
    top_pt = scaled_y1 * points_per_pixel
    bottom_pt = scaled_y2 * points_per_pixel

    # Flip Y-coordinates for PDF's bottom-left origin
    pdf_top_pt = A4_HEIGHT_PT - top_pt
    pdf_bottom_pt = A4_HEIGHT_PT - bottom_pt

    # Calculate dimensions
    width_pt = right_pt - left_pt
    height_pt = pdf_top_pt - pdf_bottom_pt

    return left_pt, pdf_bottom_pt, width_pt, height_pt


if __name__ == "__main__":
    # Test the selector
    import sys

    if len(sys.argv) < 2:
        print("Usage: python image_roi_selector.py <image_path>")
        sys.exit(1)

    image_path = Path(sys.argv[1])
    if not image_path.exists():
        print(f"Image not found: {image_path}")
        sys.exit(1)

    roi = select_content_area(image_path)
    if roi:
        print(f"Selected ROI (pixels): {roi}")
        x1, y1, x2, y2 = roi
        width_px = x2 - x1
        height_px = y2 - y1
        left_pt, bottom_pt, width_pt, height_pt = roi_to_content_box(
            roi, 2480, 3508
        )  # A4 at 300 DPI
        print(
            f"ContentBox (points): left={left_pt:.2f}, bottom={bottom_pt:.2f}, width={width_pt:.2f}, height={height_pt:.2f}"
        )
    else:
        print("Selection cancelled.")
