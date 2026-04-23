from __future__ import annotations
from dataclasses import dataclass
import json
from typing import Any, Union, Optional

import numpy as np
import pathlib

import xlwings as xw
import pandas as pd
import matplotlib.pyplot as plt

from shapely.geometry import Polygon
from shapely import wkt, voronoi_polygons
from shapely.geometry import MultiPolygon
from shapely.geometry import GeometryCollection, Polygon, Point
from shapely.ops import voronoi_diagram

from papermodels.paper.annotations import scale_annotations, filter_annotations, annotations_to_shapely
from papermodels.paper import annotations, fdf, plot
from papermodels.db.data_model import Annotation

import os
# To open a dialogue box to select fdf file 
import tkinter as tk
from tkinter import filedialog



def load_annotations(file_list: list[str], scale_factor: Optional[float] = None, labels: Optional[list[str]] = None) -> dict[str, list[Annotation]]:
    
    """
    Returns a dict whose keys are each file name in 'file_list' and values are a list
    of annotations found in the files. If 'scale_factor' is specified, the resulting
    annotation geometries are scaled by 'scale_factor'.
    'labels' - Labels to be used as dict keys for each file in 'file_list'
    
    """
    annot_data = {}
    for idx, file_name in enumerate(file_list):
        annots = fdf.read_annotations(file_name)
        if scale_factor is not None:
            annots = annotations.scale_annotations(annots, scale=scale_factor)
        if labels is not None:
            if len(labels) != len(file_list):
                raise ValueError(f"Length of labels must match length file list. {len(file_list)=}, {len(labels)=}")
            annot_data.update({labels[idx]: annots})
    return annot_data

# def plot_shear_wall_layout(ax, x_list, y_list, lengths, color, label_prefix):
#     """Plots shear walls in a given direction."""
#     for i, (x, y, length) in enumerate(zip(x_list, y_list, lengths)):
#         if color == 'blue':  # Vertical (north-south)
#             ax.plot([x, x], [y, y + length], label=f"{label_prefix} Wall {i+1}", color=color)
#         else:  # Horizontal (east-west)
#             ax.plot([x, x + length], [y, y], label=f"{label_prefix} Wall {i+1}", color=color)


# def plot_shear_wall_layout(ax, x_list, y_list, lengths, color, label_prefix):
#     """Plots shear walls and labels them with numbers."""
#     for i, (x, y, length) in enumerate(zip(x_list, y_list, lengths), start=1):
#         if color == 'blue':  # Vertical (NS)
#             ax.plot([x, x], [y, y + length], color=color)
#             ax.text(x, y + length / 2, f"{label_prefix}{i}", color=color, fontsize=8, ha='center', va='center')
#         else:  # Horizontal (EW)
#             ax.plot([x, x + length], [y, y], color=color)
#             ax.text(x + length / 2, y, f"{label_prefix}{i}", color=color, fontsize=8, ha='center', va='center')

def plot_shear_wall_layout(ax, x_list, y_list, lengths, color, label_prefix):
    """Plots shear walls and labels them slightly above/beside the walls."""
    for i, (x, y, length) in enumerate(zip(x_list, y_list, lengths), start=1):
        label = f"{label_prefix}{i}"
        if color == 'blue':  # Vertical (NS wall)
            ax.plot([x, x], [y, y + length], color=color)
            ax.text(x+1.0, y + length / 2 , label,  # x + offset
                    color=color, fontsize=8, ha='center', va='bottom')
        else:  # Horizontal (EW wall)
            ax.plot([x, x + length], [y, y], color=color)
            ax.text(x + length / 2, y + 0.3, label,  # y + offset
                    color=color, fontsize=8, ha='center', va='bottom')


def rigid_diaphragm_data():
    #___________________________________________________
    # Get the name of the Excel file
    file_name = xw.Book.caller().fullname
    wb = xw.Book(file_name)
    ws = wb.sheets.active
    #___________________________________________________
    
    # file_name = 'Wood_lateral_Spreadsheet_R2.xlsm'
    # sheet_name = 'Master_Template'

    # wb = xw.Book(file_name)
    # sheet = wb.sheets[sheet_name]
    # ws = sheet


    # Manual entry to this code
    # # Get the full path of the Excel file
    # excel_path = pathlib.Path(xw.Book.caller().fullname)
    # project_dir = excel_path.parent

    # # Build full path to the .fdf file
    # files = [str(project_dir / "Roof Wall Plan.fdf")]




    # __________________________________________________________________
    # 📂 Show file picker to select the .fdf file
    root = tk.Tk()
    root.withdraw()  # Hide the root window
    fdf_path = filedialog.askopenfilename(
        title="Select FDF File",
        filetypes=[("FDF files", "*.fdf")],
        initialdir="."  # Start in current dir (can customize)
    )

    if not fdf_path:
        print("No file selected. Operation cancelled.")
        return

    print(f"Selected FDF file: {fdf_path}")

    files = [fdf_path]

    # Show the file path in Excel
    ws['D28'].value = f"Used FDF file: {fdf_path}"
    ws['D28'].api.Font.Bold = True
    # __________________________________________________________________


    # Define scaling factor
    scaling_factor = ws['I24'].value



    # Floor diaphragm data
    #----------------------------------------------------------------------

    annots_by_diaphragm = load_annotations(file_list = files, scale_factor= scaling_factor, labels=['diaphragm'])


    floor_properties={'line_weight': 1.0}
    for label, annots in annots_by_diaphragm.items():
        # panel_area_annots = annotations.filter_annotations(annots, panel_area_properties)
        floor_annots = annotations.filter_annotations(annots, floor_properties)

    # To see the ouytput
    floor_annots

    # To plot
    #----------------------------------------------------------------------
    plot.plot_annotations(floor_annots, size=4, dpi=200)


    #----------------------------------------------------------------------
    # North South direction wall data
    #----------------------------------------------------------------------

    ns_sw_properties={'line_weight': 2.0}
    for label, annots in annots_by_diaphragm.items():
        # panel_area_annots = annotations.filter_annotations(annots, panel_area_properties)
        ns_sw_annots = annotations.filter_annotations(annots, ns_sw_properties)
    # To see the ouytput
    ns_sw_annots

    # To plot
    #----------------------------------------------------------------------
    plot.plot_annotations(ns_sw_annots, size=4, dpi=200)


    #----------------------------------------------------------------------
    # East west direction wall data
    #----------------------------------------------------------------------

    ew_sw_properties={'line_weight': 3.0}
    for label, annots in annots_by_diaphragm.items():
        # panel_area_annots = annotations.filter_annotations(annots, panel_area_properties)
        ew_sw_annots = annotations.filter_annotations(annots, ew_sw_properties)

    # To see the ouytput
    ew_sw_annots
    # To plot
    #----------------------------------------------------------------------
    plot.plot_annotations(ew_sw_annots, size=4, dpi=200)


    #----------------------------------------------------------------------
    # Plot combined data
    #----------------------------------------------------------------------

    #----------------------------------------------------------------------
    # Read origin shift values from cells I19 and I20
    #----------------------------------------------------------------------

    x_shift = ws.range('I19').value or 0
    y_shift = ws.range('I20').value or 0

    #----------------------------------------------------------------------
    # North South direction wall coordinate data
    #----------------------------------------------------------------------

    # Initialize empty lists to store x-coordinates, y-coordinates, and lengths
    x_coords = []
    y_coords = []
    lengths_ns = []

    # Loop through each annotation in the north-south wall annotations
    for annot in ns_sw_annots:
        # Extract vertices from the annotation
        vertices = annot.vertices
        
        # Extract coordinates for the two endpoints of the wall
        x1, y1 = vertices[0], vertices[1]  # First endpoint
        x2, y2 = vertices[2], vertices[3]  # Second endpoint
        
        # Determine the bottom (initial) and top (final) coordinates
        if y1 < y2:  # If y1 is smaller, it's the bottom
            x_initial, y_initial = x1, y1
            x_final, y_final = x2, y2
        else:  # Otherwise, y2 is the bottom
            x_initial, y_initial = x2, y2
            x_final, y_final = x1, y1
        
        # Calculate the length of the wall (distance between the two points)
        length = abs(y_final - y_initial)  # For north-south walls, x stays constant
        
        # Append the extracted values to the respective lists
        # x_coords.append(x_initial)
        # y_coords.append(y_initial)

        # Apply coordinate shift
        x_coords.append(x_initial - x_shift)
        y_coords.append(y_initial - y_shift)
        lengths_ns.append(length)

    # Output the extracted lists
    print("Initial X-Coordinates:", x_coords)
    print("Initial Y-Coordinates (Bottom):", y_coords)
    print("Lengths:", lengths_ns)


    #----------------------------------------------------------------------
    # East west direction wall coordinate data
    #----------------------------------------------------------------------

    # Initialize empty lists to store x-coordinates, y-coordinates, and lengths
    ew_x_coords = []
    ew_y_coords = []
    lengths_ew = []

    # Loop through each annotation in the east-west wall annotations
    for annot in ew_sw_annots:
        # Extract vertices from the annotation
        vertices = annot.vertices
        
        # Extract coordinates for the two endpoints of the wall
        x1, y1 = vertices[0], vertices[1]  # First endpoint
        x2, y2 = vertices[2], vertices[3]  # Second endpoint
        
        # Determine the left (initial) and right (final) coordinates
        if x1 < x2:  # If x1 is smaller, it's the left
            x_initial, y_initial = x1, y1
            x_final, y_final = x2, y2
        else:  # Otherwise, x2 is the left
            x_initial, y_initial = x2, y2
            x_final, y_final = x1, y1
        
        # Calculate the length of the wall (distance between the two points)
        length = abs(x_final - x_initial)  # For east-west walls, y stays constant
        
        # Append the extracted values to the respective lists
        # ew_x_coords.append(x_initial)
        # ew_y_coords.append(y_initial)

        # Apply coordinate shift
        ew_x_coords.append(x_initial - x_shift)
        ew_y_coords.append(y_initial - y_shift)
        lengths_ew.append(length)

    # Output the extracted lists
    print("Initial X-Coordinates (EW Walls):", ew_x_coords)
    print("Initial Y-Coordinates (EW Walls):", ew_y_coords)
    print("Lengths (EW Walls):", lengths_ew)

    #----------------------------------------------------------------------
    # All output to excel 
    #----------------------------------------------------------------------

    ws['E34'].options(transpose=True).value = lengths_ns
    ws['G34'].options(transpose=True).value = x_coords
    ws['H34'].options(transpose=True).value = y_coords
    ws['L34'].options(transpose=True).value = lengths_ew
    ws['N34'].options(transpose=True).value = ew_x_coords
    ws['O34'].options(transpose=True).value = ew_y_coords



    #----------------------------------------------------------------------
    # Plot combined walls 
    #----------------------------------------------------------------------

    # Delete previous image (if it exists)
    for pic in ws.pictures:
        if pic.name == "ShearWallLayout":
            pic.delete()


    # Create a matplotlib figure and axis
    fig, ax = plt.subplots(figsize=(6, 6))

    # Plot NS walls in blue
    plot_shear_wall_layout(ax, x_coords, y_coords, lengths_ns, color='blue', label_prefix='NS')

    # Plot EW walls in red
    plot_shear_wall_layout(ax, ew_x_coords, ew_y_coords, lengths_ew, color='red', label_prefix='EW')

    # Set plot details
    ax.set_aspect('equal')
    ax.set_title("Shear Wall Layout")
    ax.set_xlabel("X Coordinate")
    ax.set_ylabel("Y Coordinate")
    # ax.legend()

    # Save the plot as a temporary PNG image
    img_path = os.path.join(os.getcwd(), "shear_wall_plot.png")
    plt.savefig(img_path, dpi=150, bbox_inches='tight')
    plt.close(fig)

    # Insert image into Excel (e.g., cell 'D2')
    ws.pictures.add(img_path, name="ShearWallLayout", update=True, left=ws.range("V5").left, top=ws.range("V5").top)

    # Optional: delete the image file after inserting if not needed
    os.remove(img_path)



    wb.close







