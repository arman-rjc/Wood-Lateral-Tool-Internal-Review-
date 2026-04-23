# ------------------------------------------------------------------------------
# Future Imports
# ------------------------------------------------------------------------------
from __future__ import annotations
import time
# ------------------------------------------------------------------------------
# Standard Library Imports
# ------------------------------------------------------------------------------
import os
import math
import json
import datetime
from math import sqrt, sin, tan
from dataclasses import dataclass
from typing import Any, Union, Optional, List

# ------------------------------------------------------------------------------
# GUI Imports (for file dialog)
# ------------------------------------------------------------------------------
import tkinter as tk
from tkinter import filedialog

# ------------------------------------------------------------------------------
# Numerical & Data Processing
# ------------------------------------------------------------------------------
import numpy as np
import pandas as pd

# ------------------------------------------------------------------------------
# Plotting & Visualization
# ------------------------------------------------------------------------------
import matplotlib.pyplot as plt
import matplotlib.patches as mp
from matplotlib.collections import PatchCollection
from matplotlib.patches import Rectangle, Circle, Polygon
from IPython.display import Markdown, HTML, Image, SVG, Video, display

# ------------------------------------------------------------------------------
# Geometry & Structural Analysis
# ------------------------------------------------------------------------------
import pycba as cba  # Main structural analysis package
from shapely.geometry import GeometryCollection, Polygon, Point, MultiPoint
from shapely.ops import voronoi_diagram

# ------------------------------------------------------------------------------
# Section Properties (sectionproperties library)
# ------------------------------------------------------------------------------
# from sectionproperties.pre.geometry import Geometry, CompoundGeometry
# from sectionproperties.pre.library import (
#     primitive_sections as primitives,
#     steel_sections as steel_geom,
#     concrete_sections as conc_geom,
#     nastran_sections as nastran,
# )
# from sectionproperties.pre.pre import Material
# from sectionproperties.analysis.section import Section

# ------------------------------------------------------------------------------
# External Tools & Utilities
# ------------------------------------------------------------------------------
from rich import print
from rich import pretty
import xlwings as xw  # Excel automation

# ------------------------------------------------------------------------------
# Commented/Optional Imports
# ------------------------------------------------------------------------------
# from handcalcs.render import *
# from handcalcs.decorator import handcalc
# from papermodels.paper import annotations, fdf, plot
# from title import title_block
# from shear_wall_design_master_func_R1 import *


def factored_compressive_resistance(n,d,L):
    phi = 0.8
    f_c = 11.5
    K_D = 1.15
    K_H = 1.0
    K_Sc = 1.0
    K_T = 1.0
    K_SE = 1.0
    K_e = 1.0

    b = 38
    
    A = n*b*d
    E_05 = 6500
    
    C_cd = L/d

    K_zcd = 6.3*(d*L)**-0.13
    F_c = f_c*(K_D*K_H*K_Sc*K_T)
    
    K_cd = (1+(F_c*K_zcd*C_cd**3)/(35*E_05*K_SE*K_T))**-1
    
    P_r = phi*F_c*A*K_zcd*K_cd
    P_r_built_up = (0.6*P_r)/1000
    return P_r_built_up



def unit_lateral_strength_resistance(d_f, t_1, t_2, J_x, G,G_f3):

    f_y = 50*(16-d_f)
    p_head = 3*d_f
    p_point = 5*d_f

    f_1 =  51*(1-0.1*d_f)
    f_2 = 50*G*(1-0.01*d_f)*J_x
    f_3 = 110*G_f3**1.8*(1-0.01*d_f)*J_x

    
    a = f_1*d_f*t_1
    b = f_2*d_f*t_2
    c = 0.5*f_2*d_f*t_2
    d = f_1*d_f**2*(sqrt((f_y*f_3)/(6*(f_1+f_3)*f_1))+(t_1/(5*d_f)))
    e = f_1*d_f**2*(sqrt((f_y*f_3)/(6*(f_1+f_3)*f_1))+(t_2/(5*d_f)))
    f = f_1*d_f**2*(1/5)*((t_1/d_f)+((f_2/f_1)*(t_2/d_f)))
    g = f_1*d_f**2*sqrt((2*f_3*f_y)/(3*(f_1+f_3)*f_1))
    
    n_u = min(a,b,d,e,f,g)
    
    return n_u


def fastener_spacing_factor(s):
    if s>= 150:
        J_s = 1.0
    else:
        J_s = 1- ((150-s)/150)**4.2
    return J_s



def sheathing_to_framing_shear(phi,N_u,s,J_D,n_s,J_us,J_s,J_hd):
    V_rs = phi*(N_u/s)*J_D*n_s*J_us*J_s*J_hd
    return V_rs


@dataclass
class ThicknessData:
    nominal_thickness: float
    no_of_plies: int
    Ba_0: int
    Ba_90: int
    Bv: int

# Creating a list of ThicknessData objects
data_list: List[ThicknessData] = [
    ThicknessData(7.5, 3, 55000, 24000, 3400),
    ThicknessData(9.5, 3, 55000, 28000, 4300),
    ThicknessData(12.5, 3, 81000, 39000, 5700),
    ThicknessData(15.5, 4, 59000, 75000, 7100),
    ThicknessData(18.5, 5, 83000, 69000, 8600),
    ThicknessData(20.5, 5, 100000, 89000, 9500),
    ThicknessData(22.5, 6, 130000, 69000, 10000),
    ThicknessData(25.5, 7, 120000, 98000, 12000),
]

# Convert to dictionary for O(1) lookup instead of O(n) list iteration
thickness_dict = {data.nominal_thickness: data for data in data_list}


# Function to get the data based on nominal thickness (OPTIMIZED)
def get_data_by_thickness(thickness: float) -> Optional[ThicknessData]:
    return thickness_dict.get(thickness)



def panel_buckling_strength(a,b,t,B_v,B_a0,B_a90):
    alpha = (a/b)*(B_a90/B_a0)**(1/4)
    eta = (2*B_v)/sqrt(B_a0*B_a90)
    k_pb = 1.7*(eta+1)*math.exp((-alpha/(0.05*eta+0.75)))+(0.5*eta+0.8) 
    v_pb = k_pb*((math.pi**2*t**2)/(3000*b))*(B_a0*B_a90**3)**(1/4) 
    return alpha,eta,k_pb,v_pb



def panel_buckling_shear(phi,K_D,K_s,K_T,v_pb):
    V_rs = phi*v_pb*K_D*K_s*K_T
    return V_rs


# -----------------------------------------------------------------------------------
# Deflection Calculation Helper Functions
# -----------------------------------------------------------------------------------

def get_bv(panel_type: str, thickness: float) -> int:
    result = bv_value_df[(bv_value_df["Panel Type"] == panel_type) & (bv_value_df["Thickness"] == thickness)]
    if not result.empty:
        return result.iloc[0]["BV"]
    return "Not Available"

def get_elasticity(species: str, grade: str) -> tuple:
    result = E_value_df[(E_value_df["Species"] == species) & (E_value_df["Grade"] == grade)]
    if not result.empty:
        return result.iloc[0]["Epar"], result.iloc[0]["Eperp"]
    return "Not Available", "Not Available"

def deflection_due_to_bending(V, H, EI_tr, M):
    return ((V * H ** 3) / (3 * EI_tr)) + ((M * H ** 2) / (2 * EI_tr))

def deflection_due_to_panel_shear(V, H, L, B_v):
    return (V * H) / (L * B_v)

def deflection_due_to_wall_anchorage(d_a, H, L_s):
    return (H / L_s) * d_a

def deflection_due_to_rotation_at_bottom(H_i_list, theta_all, alpha_all):
    return H_i_list * (theta_all + alpha_all)

def total_deflection(D_bending, D_panel_shear, D_nail_slip, D_wall_anchorage, D_rotation_bottom):
    return D_bending + D_panel_shear + D_nail_slip + D_wall_anchorage + D_rotation_bottom


   
# Panel thickness, type and Bv values
bv_value = [
    {"Panel Type": "DFP", "Thickness": 9.5, "BV": 5500},
    {"Panel Type": "DFP", "Thickness": 12.5, "BV": 6900},
    {"Panel Type": "DFP", "Thickness": 15.5, "BV": 8400},
    {"Panel Type": "DFP", "Thickness": 18.5, "BV": 9800},
    {"Panel Type": "CSP", "Thickness": 9.5, "BV": 4300},
    {"Panel Type": "CSP", "Thickness": 12.5, "BV": 5700},
    {"Panel Type": "CSP", "Thickness": 15.5, "BV": 7100},
    {"Panel Type": "CSP", "Thickness": 18.5, "BV": 8600},
    {"Panel Type": "OSB", "Thickness": 9.5, "BV": 10000},
    {"Panel Type": "OSB", "Thickness": 11.0, "BV": 11000},
    {"Panel Type": "OSB", "Thickness": 12.0, "BV": 11000},
    {"Panel Type": "OSB", "Thickness": 15.0, "BV": 11000},
    {"Panel Type": "OSB", "Thickness": 18.0, "BV": 12000}
]

# Convert to DataFrame
bv_value_df = pd.DataFrame(bv_value)
# OPTIMIZATION: Create index for faster lookups
bv_value_df = bv_value_df.set_index(['Panel Type', 'Thickness'])
    
# Define the data as a list of dictionaries
E_value = [
    {"Species": "D.Fir-L", "Grade": "S.S.", "Epar": 12500, "Eperp": 625},
    {"Species": "D.Fir-L", "Grade": "No.1/No.2", "Epar": 11000, "Eperp": 550},
    {"Species": "D.Fir-L", "Grade": "No.3/Stud", "Epar": 10000, "Eperp": 500},
    {"Species": "Hem-Fir", "Grade": "S.S.", "Epar": 12000, "Eperp": 600},
    {"Species": "Hem-Fir", "Grade": "No.1/No.2", "Epar": 11000, "Eperp": 550},
    {"Species": "Hem-Fir", "Grade": "No.3/Stud", "Epar": 10000, "Eperp": 500},
    {"Species": "S-P-F", "Grade": "S.S.", "Epar": 10500, "Eperp": 525},
    {"Species": "S-P-F", "Grade": "No.1/No.2", "Epar": 9500, "Eperp": 475},
    {"Species": "S-P-F", "Grade": "No.3/Stud", "Epar": 9000, "Eperp": 450},
    {"Species": "Northern", "Grade": "S.S.", "Epar": 7500, "Eperp": 375},
    {"Species": "Northern", "Grade": "No.1/No.2", "Epar": 7000, "Eperp": 350},
    {"Species": "Northern", "Grade": "No.3/Stud", "Epar": 6500, "Eperp": 325}
]

# Convert to DataFrame
E_value_df = pd.DataFrame(E_value)
# OPTIMIZATION: Create index for faster lookups
E_value_df = E_value_df.set_index(['Species', 'Grade'])

E_value_df   


# Data setup
# Data setup
holddown_data = {
    'Model No.': ['ATUD6-2', 'ATUD9', 'ATUD9-2', 'ATUD9-3', 'ATUD14', 'TUD10',
                  'RTUD4B', 'RTUD5', 'RTUD6', 'RTUD7', 'RTUD8',
                  'CTUD55', 'CTUD65', 'CTUD66', 'CTUD75', 'CTUD76', 'CTUD77',
                  'CTUD87', 'CTUD88', 'CTUD97', 'CTUD98', 'CTUD99'],

    'Diameter (in.)': [0.750, 1.125, 1.125, 1.125, 1.750, 1.250,
                       0.500, 0.625, 0.750, 0.875, 1.000,
                       0.625, 0.750, 0.750, 0.875, 0.875, 0.875,
                       1.000, 1.000, 1.125, 1.125, 1.125],

    'Seating Increment (DR) (in.)': [0.004, 0.002, 0.002, 0.002, 0.005, 0.001,
                                     0.048, 0.056, 0.057, 0.059, 0.066,
                                     0.004, 0.003, 0.003, 0.003, 0.003, 0.003,
                                     0.003, 0.003, 0.003, 0.003, 0.003],

    'Deflection at Factored Resistance (DF) (in.)': [0.025, 0.014, 0.044, 0.040, 0.017, 0.033,
                                                     0.012, 0.007, 0.011, 0.013, 0.037,
                                                     0.008, 0.070, 0.070, 0.070, 0.070, 0.070,
                                                     0.038, 0.038, 0.038, 0.038, 0.038],

    'Seating Increment (DR) (mm)': [0.102, 0.051, 0.051, 0.051, 0.127, 0.025,
                                    1.219, 1.422, 1.448, 1.499, 1.676,
                                    0.102, 0.076, 0.076, 0.076, 0.076, 0.076,
                                    0.076, 0.076, 0.076, 0.076, 0.076],

    'Deflection at Factored Resistance (DF) (mm)': [0.635, 0.356, 1.118, 1.016, 0.432, 0.838,
                                                    0.305, 0.178, 0.279, 0.330, 0.940,
                                                    0.203, 1.778, 1.778, 1.778, 1.778, 1.778,
                                                    0.965, 0.965, 0.965, 0.965, 0.965]
}

df_holddown = pd.DataFrame(holddown_data)
# OPTIMIZATION: Set index for faster lookups
df_holddown = df_holddown.set_index('Model No.')

# Convert to DataFrame
df_holddown


# Data setup
tr_data = {
    'Model no.': ['SR4', 'SR5', 'SR6', 'SR7', 'SR8', 'SR9', 'SR10', 
                'SR4H', 'SR5H', 'SR6H', 'SR7H', 'SR8H', 'SR9H', 
                'SR10H', 'SR9H150', 'SR10H150'],
    'Rod diameter': [0.5, 0.625, 0.75, 0.875, 1, 1.125, 1.25,
                    0.5, 0.625, 0.75, 0.875, 1, 1.125, 
                    1.25, 1.125, 1.25],
    'Tr (kN)': [26.33, 42.45, 62.61, 85.79, 112.12, 141.96, 175.35,
                56.33, 90.6, 133.9, 183.54, 239.87, 303.74,
                375.14, 382.36, 485.59]
}

# Creating DataFrame
tr_data_df = pd.DataFrame(tr_data)

tr_data_df


# Data list with rod diameter, strong rod (standard and high strength), Ag, Ane, and Tr
rod_data = [
    {"Rod Diameter": "1/2\"", "Strong Rod Standard": "SR4", "Strong Rod High Strength": "SR4H", "Ag": 98.7, "Ane": 91.6, "Tr Standard": 26, "Tr High": 56},
    {"Rod Diameter": "5/8\"", "Strong Rod Standard": "SR5", "Strong Rod High Strength": "SR5H", "Ag": 158.7, "Ane": 145.8, "Tr Standard": 43, "Tr High": 91},
    {"Rod Diameter": "3/4\"", "Strong Rod Standard": "SR6", "Strong Rod High Strength": "SR6H", "Ag": 234.2, "Ane": 215.5, "Tr Standard": 63, "Tr High": 134},
    {"Rod Diameter": "7/8\"", "Strong Rod Standard": "SR7", "Strong Rod High Strength": "SR7H", "Ag": 321.3, "Ane": 298.1, "Tr Standard": 86, "Tr High": 184},
    {"Rod Diameter": "1\"", "Strong Rod Standard": "SR8", "Strong Rod High Strength": "SR8H", "Ag": 419.4, "Ane": 391.0, "Tr Standard": 112, "Tr High": 240},
    {"Rod Diameter": "1 1/8\"", "Strong Rod Standard": "SR9", "Strong Rod High Strength": "SR9H", "Ag": 531.6, "Ane": 492.3, "Tr Standard": 142, "Tr High": 304},
    {"Rod Diameter": "1 1/4\"", "Strong Rod Standard": "SR10", "Strong Rod High Strength": "SR10H", "Ag": 670.3, "Ane": 625.2, "Tr Standard": 179, "Tr High": 383},
    {"Rod Diameter": "1 3/8\"", "Strong Rod Standard": "SR11", "Strong Rod High Strength": "SR11H", "Ag": 811.0, "Ane": 745.2, "Tr Standard": 217, "Tr High": 464},
    {"Rod Diameter": "1 1/2\"", "Strong Rod Standard": "SR12", "Strong Rod High Strength": "SR12H", "Ag": 981.9, "Ane": 906.4, "Tr Standard": 262, "Tr High": 561},
    {"Rod Diameter": "1 3/4\"", "Strong Rod Standard": "SR14", "Strong Rod High Strength": "SR14H", "Ag": 1332.9, "Ane": 1225.8, "Tr Standard": 356, "Tr High": 762},
    {"Rod Diameter": "2\"", "Strong Rod Standard": "SR16", "Strong Rod High Strength": "SR16H", "Ag": 1810.3, "Ane": 1611.6, "Tr Standard": 483, "Tr High": 1033}
]

# Creating DataFrame
rod_data_df = pd.DataFrame(rod_data)
# OPTIMIZATION: Create lookups for both standard and high strength
rod_lookup_standard = {rod["Strong Rod Standard"]: rod for rod in rod_data}
rod_lookup_high = {rod["Strong Rod High Strength"]: rod for rod in rod_data}

rod_data_df


# Sample data structure as a list of dictionaries
shear_clip_data_table = [
    {"Stud Species": "D.Fir-L", "A35": 4.25, "LTP4": 3.63, "LTP5": 3.85, "LS70": 4.60, "LS90": 5.52},
    {"Stud Species": "Hem-Fir", "A35": 3.00, "LTP4": 2.58, "LTP5": 2.74, "LS70": 3.58, "LS90": 5.00},
    {"Stud Species": "S-P-F", "A35": 2.63, "LTP4": 2.25, "LTP5": 2.39, "LS70": 2.97, "LS90": 4.27},
    {"Stud Species": "Northern", "A35": 2.13, "LTP4": 1.79, "LTP5": 1.90, "LS70": 2.36, "LS90": 3.52}
]

# OPTIMIZATION: Create dictionary for O(1) lookup
shear_clip_lookup = {item["Stud Species"]: item for item in shear_clip_data_table}


bearing_plate_data = [
    {"Model No.": "BP1/2x3x3", "D.Fir-L (kN)": 9.1, "S-P-F (kN)": 7.2},
    {"Model No.": "BP1/2x4x4", "D.Fir-L (kN)": 16.1, "S-P-F (kN)": 12.8},
    {"Model No.": "BP3/4x3x3", "D.Fir-L (kN)": 9.1, "S-P-F (kN)": 7.2},
    {"Model No.": "BP3/4x4x4", "D.Fir-L (kN)": 16.1, "S-P-F (kN)": 12.8},
    {"Model No.": "BP3/4x4x5", "D.Fir-L (kN)": 20.1, "S-P-F (kN)": 16.0},
    {"Model No.": "BP3/4x5x5", "D.Fir-L (kN)": 25.1, "S-P-F (kN)": 20.0},
    {"Model No.": "BP7/8x4x5", "D.Fir-L (kN)": 20.1, "S-P-F (kN)": 16.0},
    {"Model No.": "BP7/8x5x5", "D.Fir-L (kN)": 25.1, "S-P-F (kN)": 20.0},
    {"Model No.": "BP1x4x4", "D.Fir-L (kN)": 16.1, "S-P-F (kN)": 12.8},
    {"Model No.": "BP1x5x5", "D.Fir-L (kN)": 25.1, "S-P-F (kN)": 20.0},
    {"Model No.": "BP1-1/8x5x5", "D.Fir-L (kN)": 25.1, "S-P-F (kN)": 20.0},
    {"Model No.": "BP1-1/4x5x5", "D.Fir-L (kN)": 25.1, "S-P-F (kN)": 20.0},
    {"Model No.": "BP1-1/4x6x6", "D.Fir-L (kN)": 36.1, "S-P-F (kN)": 28.8},
    {"Model No.": "BP1-1/4x7x7", "D.Fir-L (kN)": 49.1, "S-P-F (kN)": 39.2}
]

# OPTIMIZATION: Create dictionary for O(1) lookup
bearing_plate_lookup = {item["Model No."]: item for item in bearing_plate_data}


# OPTIMIZATION: Update get_bv to use indexed DataFrame
def get_bv(panel_type: str, thickness: float) -> int:
    try:
        return bv_value_df.loc[(panel_type, thickness), "BV"]
    except KeyError:
        return "Not Available"

# OPTIMIZATION: Update get_elasticity to use indexed DataFrame
def get_elasticity(species: str, grade: str) -> tuple:
    try:
        row = E_value_df.loc[(species, grade)]
        return row["Epar"], row["Eperp"]
    except KeyError:
        return "Not Available", "Not Available"


def indv_shear_wall_analysis():
    start_time = time.perf_counter()
    #___________________________________________________
    # Get the name of the Excel file
    file_name = xw.Book.caller().fullname
    wb = xw.Book(file_name)
    ws = wb.sheets.active

    # ------------------------------------------------------------------------------
    # Read number of storeys and generate lists
    # ------------------------------------------------------------------------------
    no_of_storey = int(ws['D14'].value)
    print(f"Number of storeys: {no_of_storey}")

    # ------------------------------------------------------------------------------
    # Read Panel Information (Dynamic Based on no_of_storey)
    # ------------------------------------------------------------------------------
    start_row = 20
    end_row = start_row + no_of_storey - 1

    # Helper function to ensure we get a list/array even for single values or None
    def safe_read_range(range_str, default_type='float'):
        value = ws.range(range_str).value
        if value is None:
            return np.zeros(no_of_storey) if default_type == 'float' else np.array([''] * no_of_storey)
        elif isinstance(value, (int, float, str)):
            return np.array([value])
        else:
            return np.array(value)

    # OPTIMIZATION: Read all data in single batch operations
    panel_type_list = safe_read_range(f'J{start_row}:J{end_row}', 'string')
    panel_thickness_list = safe_read_range(f'K{start_row}:K{end_row}')
    panel_side_list = safe_read_range(f'L{start_row}:L{end_row}', 'string')
    nail_length_list = safe_read_range(f'M{start_row}:M{end_row}')
    nail_diameter_list = safe_read_range(f'N{start_row}:N{end_row}')
    nail_spacing_list = safe_read_range(f'O{start_row}:O{end_row}')

    phi_data_list = safe_read_range(f'R{start_row}:R{end_row}')
    K_D_data_list = safe_read_range(f'S{start_row}:S{end_row}')
    K_SF_data_list = safe_read_range(f'T{start_row}:T{end_row}')
    J_D_data_list = safe_read_range(f'U{start_row}:U{end_row}')
    n_s_data_list = safe_read_range(f'V{start_row}:V{end_row}')
    J_us_data_list = safe_read_range(f'W{start_row}:W{end_row}')
    J_s_data_list = safe_read_range(f'X{start_row}:X{end_row}')
    J_hd_data_list = safe_read_range(f'Y{start_row}:Y{end_row}')
    K_T_data_list = safe_read_range(f'Z{start_row}:Z{end_row}')
    t2_data_list = safe_read_range(f'AA{start_row}:AA{end_row}')
    J_x_data_list = safe_read_range(f'AB{start_row}:AB{end_row}')
    G_data_list = safe_read_range(f'AC{start_row}:AC{end_row}')
    G_f3_data_list = safe_read_range(f'AD{start_row}:AD{end_row}')
    K_s_data_list = safe_read_range(f'AE{start_row}:AE{end_row}')
    a_data_list = safe_read_range(f'AF{start_row}:AF{end_row}')
    b_data_list = safe_read_range(f'AG{start_row}:AG{end_row}')

    species_list = safe_read_range(f'AJ{start_row}:AJ{end_row}', 'string')
    species_grade_list = safe_read_range(f'AK{start_row}:AK{end_row}', 'string')
    stud_type_list = safe_read_range(f'AL{start_row}:AL{end_row}', 'string')
    no_of_stud_list = safe_read_range(f'AM{start_row}:AM{end_row}')

    holddown_type_list = safe_read_range(f'AN{start_row}:AN{end_row}', 'string')
    holddown_model_list = safe_read_range(f'AO{start_row}:AO{end_row}', 'string')
    holddown_quantity_list = safe_read_range(f'AP{start_row}:AP{end_row}')

    tud_data_list = safe_read_range(f'AS{start_row}:AS{end_row}', 'string')
    bp_type_data_list = safe_read_range(f'AU{start_row}:AU{end_row}', 'string')
    shear_clip_data_list = safe_read_range(f'AV{start_row}:AV{end_row}', 'string')

    # Convert species_list to list for lookups (only when needed)
    species_list_tolist = species_list.tolist()

    # ------------------------------------------------------------------------------
    # Read Dimensional Data
    # ------------------------------------------------------------------------------
    start_row_dim = 20
    end_row_dim = start_row_dim + no_of_storey - 1

    shear_wall_height_list = safe_read_range(f'B{start_row_dim}:B{end_row_dim}')
    shear_wall_length_list = safe_read_range(f'C{start_row_dim}:C{end_row_dim}')
    stud_height_mm = safe_read_range(f'AX{start_row_dim}:AX{end_row_dim}')

    print("Shear wall heights:", shear_wall_height_list)
    print("Shear wall lengths:", shear_wall_length_list)

    # Unit conversions (vectorized)
    H_i_list_mm = shear_wall_height_list * 1000
    L_i_list_mm = shear_wall_length_list * 1000

    # ------------------------------------------------------------------------------
    # Read Force/Load Data
    # ------------------------------------------------------------------------------
    start_row_force = 20
    end_row_force = start_row_force + no_of_storey - 1

    Force_list = safe_read_range(f'D{start_row_force}:D{end_row_force}')
    Cumulative_force_list = np.cumsum(Force_list[::-1])[::-1]
    V_i_list_N = Cumulative_force_list * 1000
    ve_list = (Cumulative_force_list / shear_wall_length_list)

    print("Force list:", Force_list)
    print("Cumulative force list:", Cumulative_force_list)

    # ------------------------------------------------------------------------------
    # Dead and Live Load Calculations
    # ------------------------------------------------------------------------------
    start_row_load = 20
    end_row_load = start_row_load + no_of_storey - 1

    dead_load_list = safe_read_range(f'E{start_row_load}:E{end_row_load}')
    live_load_list = safe_read_range(f'F{start_row_load}:F{end_row_load}')

    dead_load_cum = np.cumsum(dead_load_list[::-1])[::-1]
    live_load_cum = np.cumsum(live_load_list[::-1])[::-1]

    print("Dead load:", dead_load_list)
    print("Live load:", live_load_list)
    print("Cumulative dead load:", dead_load_cum)
    print("Cumulative live load:", live_load_cum)

    # ------------------------------------------------------------------------------
    # Wall Weight
    # ------------------------------------------------------------------------------
    start_row_weight = 20
    end_row_weight = start_row_weight + no_of_storey - 1

    wall_weight_list = safe_read_range(f'D{start_row_weight}:D{end_row_weight}')
    print("Wall weights:", wall_weight_list)


    # ------------------------------------------------------------------------------
    # Moment Calculation per Storey (OPTIMIZED with vectorization)
    # ------------------------------------------------------------------------------
    Moment_Lists = np.zeros(no_of_storey)
    for i in range(no_of_storey):
        Moment_Lists[i] = np.sum(Force_list[:i+1] * np.sum(np.triu(np.tile(shear_wall_height_list[:i+1], (i+1, 1))), axis=1))
    print("Moment list:", Moment_Lists)

    # ------------------------------------------------------------------------------
    # Load Case and Force Calculations (Tf and Cf)
    # ------------------------------------------------------------------------------

    user_factor_input = ws['K21'].value
    selected_case = ws['F21'].value.strip() if ws['F21'].value else ""

    if selected_case in ["Flexible diaphragm wind", "Rigid diaphragm wind", "Envelope diaphragm wind"]:
        factor = user_factor_input
    else:
        factor = user_factor_input

    # ws['H21'].value = f"Applied load factor: {factor}"

    Tf_list = factor * ((Moment_Lists / shear_wall_length_list) - (dead_load_cum / 2))
    Cf_list = factor * ((Moment_Lists / shear_wall_length_list) + ((dead_load_cum + 0.5 * live_load_cum) / 2))

    print("Tf_list:", Tf_list)
    print("Cf_list:", Cf_list)

    

    # ------------------------------------------------------------------------------
    # Sheathing-to-Framing Strength and Buckling Calculations for Each Storey
    # ------------------------------------------------------------------------------

    # OPTIMIZATION: Pre-allocate arrays with numpy instead of lists
    n_u_array = np.zeros(no_of_storey)
    N_u_array = np.zeros(no_of_storey)
    V_rs_array = np.zeros(no_of_storey)
    alpha_array = np.zeros(no_of_storey)
    eta_array = np.zeros(no_of_storey)
    k_pb_array = np.zeros(no_of_storey)
    v_pb_array = np.zeros(no_of_storey)
    V_rsbuckling_array = np.zeros(no_of_storey)
    v_rs_govern_array = np.zeros(no_of_storey)

    # Loop through each storey using the number of storeys
    for i in range(no_of_storey):
        # Calculate unit lateral strength resistance
        n_u = unit_lateral_strength_resistance(
            nail_diameter_list[i],
            panel_thickness_list[i],
            t2_data_list[i],
            J_x_data_list[i],
            G_data_list[i],
            G_f3_data_list[i]
        )
        n_u_array[i] = n_u

        # Adjusted lateral strength
        N_u = n_u * K_D_data_list[i] * K_SF_data_list[i] * K_T_data_list[i]
        N_u_array[i] = N_u

        # Sheathing-to-framing shear resistance
        V_rs = sheathing_to_framing_shear(
            phi_data_list[i],
            N_u,
            nail_spacing_list[i],
            J_D_data_list[i],
            n_s_data_list[i],
            J_us_data_list[i],
            J_s_data_list[i],
            J_hd_data_list[i]
        )
        V_rs_array[i] = V_rs

        # Get material properties based on panel thickness (OPTIMIZED with dict lookup)
        thickness_data = get_data_by_thickness(panel_thickness_list[i])
        B_v = thickness_data.Bv
        B_a0 = thickness_data.Ba_0
        B_a90 = thickness_data.Ba_90

        # Buckling properties
        alpha, eta, k_pb, v_pb = panel_buckling_strength(
            a_data_list[i],
            b_data_list[i],
            panel_thickness_list[i],
            B_v,
            B_a0,
            B_a90
        )
        alpha_array[i] = alpha
        eta_array[i] = eta
        k_pb_array[i] = k_pb
        v_pb_array[i] = v_pb

        # Buckling shear strength
        V_rsbuckling = panel_buckling_shear(
            phi_data_list[i],
            K_D_data_list[i],
            K_s_data_list[i],
            K_T_data_list[i],
            v_pb
        )
        V_rsbuckling_array[i] = V_rsbuckling

        # Governing value (sheathing-to-framing or buckling)
        v_rs_govern = round(min(V_rs, V_rsbuckling), 2)
        multiplier = 2 if panel_side_list[i] == "B.S" else 1
        v_rs_govern_array[i] = v_rs_govern * multiplier


    # ------------------------------------------------------------------------------
    # Shear Clip Capacity Lookup (OPTIMIZED with dictionary)
    # ------------------------------------------------------------------------------

    # OPTIMIZATION: Use dictionary lookup instead of nested loops
    factored_resistance_values = np.zeros(no_of_storey)
    for i in range(no_of_storey):
        stud_species = species_list_tolist[i]
        clip_type = shear_clip_data_list[i]
        
        if stud_species in shear_clip_lookup:
            factored_resistance_values[i] = shear_clip_lookup[stud_species].get(clip_type, 0)

    print("Factored Resistance values (kN):", factored_resistance_values)


    # Deflection calculation section
    
    
    # -----------------------------------------------------------------------------------
    # Main Deflection Calculation Logic (Dynamic to no_of_storey)
    # -----------------------------------------------------------------------------------

    panel_type_list_tolist = panel_type_list.tolist()
    panel_thickness_list_tolist = panel_thickness_list.tolist()

    # Get bv values for each storey depending on panel type/thickness (OPTIMIZED)
    bv_list = np.zeros(no_of_storey)
    for i in range(no_of_storey):
        bv = get_bv(panel_type_list_tolist[i], panel_thickness_list_tolist[i])
        bv_list[i] = bv * 2 if panel_side_list[i] == "B.S" else bv

    # Elasticity in parallel and perpendicular directions (OPTIMIZED)
    epar_list = np.zeros(no_of_storey)
    eperp_list = np.zeros(no_of_storey)
    for i in range(no_of_storey):
        epar, eperp = get_elasticity(species_list[i], species_grade_list[i])
        epar_list[i] = epar
        eperp_list[i] = eperp
    epar_list_array = np.array(epar_list)

    # Modulus of elasticity for threaded rods (Et)
    Et_list = np.array([200000 for h in holddown_type_list[:no_of_storey] if h == 'Rod'])
    Et_list_array = Et_list

    # Cross-sectional area for stud configurations (OPTIMIZED with vectorization)
    A_2x6, A_2x4 = 38 * 140, 38 * 89
    Ac_list = np.where(
        stud_type_list[:no_of_storey] == '2x6',
        A_2x6 * no_of_stud_list[:no_of_storey],
        np.where(
            stud_type_list[:no_of_storey] == '2x4',
            A_2x4 * no_of_stud_list[:no_of_storey],
            0
        )
    )
    Ac_list_array = np.array(Ac_list)

    # Rod parameters from rod database (OPTIMIZED with dictionary lookup)
    ag_values = np.zeros(no_of_storey)
    ane_values = np.zeros(no_of_storey)
    A_t_values = np.zeros(no_of_storey)
    tr_values = np.zeros(no_of_storey)
    
    for i, model in enumerate(holddown_model_list[:no_of_storey]):
        rod = rod_lookup_standard.get(model) or rod_lookup_high.get(model)
        if rod:
            ag_values[i] = rod["Ag"]
            ane_values[i] = rod["Ane"]
            A_t_values[i] = 0.4 * rod["Ag"] + 0.6 * rod["Ane"]
            tr_values[i] = rod["Tr Standard"] if model in rod_lookup_standard else rod["Tr High"]
    
    At_list_array = np.array(A_t_values)

    # Combined stiffness and inertia
    n_list = Et_list_array / epar_list_array
    At_tr_list = At_list_array * n_list
    
    symmetry_case = ws['T25'].value.strip() if ws['T25'].value else ""
    Lc_list = np.zeros(no_of_storey)
    for i, (L, n_stud) in enumerate(zip(shear_wall_length_list, no_of_stud_list[:no_of_storey])):
        if symmetry_case == "symmetric":
            Lc = L * 1000 - (n_stud + 228)
        elif symmetry_case.startswith("Asym_"):
            m = int(symmetry_case.split("_")[1])
            Lc = L * 1000 - (m*38 + 9*25)
        else:
            Lc = L * 1000 - (4*38 + 9*25)
        Lc_list[i] = Lc
    Lc_list_array = np.array(Lc_list)

    # Moment of inertia and flexural rigidity (OPTIMIZED - vectorized)
    y_tr_list = (Ac_list_array * Lc_list_array) / (Ac_list_array + At_tr_list)
    I_tr_list = (At_tr_list * y_tr_list**2) + (Ac_list_array * (Lc_list_array - y_tr_list)**2)
    EI_tr_list = epar_list_array * I_tr_list

    # Bending moment and deflection
    M_list = []
    M_cumulative = [0]
    for i in range(1, no_of_storey + 1):
        M = V_i_list_N[i - 1] * H_i_list_mm[i - 1]
        M_list.append(M)
        M_cumulative.append(M_cumulative[-1] + M)
    M_cumulative = M_cumulative[:no_of_storey]

    # OPTIMIZATION: Vectorize deflection calculations
    D_bending_list = (V_i_list_N * H_i_list_mm ** 3) / (3 * EI_tr_list) + \
                     (np.array(M_cumulative) * H_i_list_mm ** 2) / (2 * EI_tr_list)

    # Panel shear deflection (OPTIMIZED - vectorized)
    D_panel_shear_list = (V_i_list_N * H_i_list_mm) / (L_i_list_mm * bv_list)

    # Nail slip calculation (OPTIMIZED - vectorized)
    v_list = V_i_list_N / L_i_list_mm
    multiplier = np.where(panel_side_list == "B.S", 2, 1)
    v_s_list = (v_list * nail_spacing_list) / multiplier
    v_s_array = np.array(v_s_list)
    en_list = ((0.013 * v_s_array) / nail_diameter_list[:no_of_storey]**2) ** 2
    D_nail_slip = 0.0025 * H_i_list_mm * en_list

    # Wall anchorage deflection (OPTIMIZED with dictionary lookup)
    seating_increments_mm = np.zeros(no_of_storey)
    deflections_mm = np.zeros(no_of_storey)
    for i, model_no in enumerate(tud_data_list[:no_of_storey]):
        try:
            seating_increments_mm[i] = df_holddown.loc[model_no, 'Seating Increment (DR) (mm)']
            deflections_mm[i] = df_holddown.loc[model_no, 'Deflection at Factored Resistance (DF) (mm)']
        except KeyError:
            pass


    # Initialize result list (OPTIMIZED with dictionary lookup)
    bp_factored_resistances = np.zeros(no_of_storey)

    # Loop dynamically over each storey
    for i in range(no_of_storey):
        model_no = bp_type_data_list[i]
        species_type = species_list_tolist[i]

        if model_no in bearing_plate_lookup:
            item = bearing_plate_lookup[model_no]
            if species_type == "D.Fir-L":
                bp_factored_resistances[i] = item["D.Fir-L (kN)"]
            elif species_type == "S-P-F":
                bp_factored_resistances[i] = item["S-P-F (kN)"]




    # Initialize list to store compressive resistance (OPTIMIZED - pre-allocate)
    cr_list = np.zeros(no_of_storey)

    # Loop through each storey dynamically
    for i in range(no_of_storey):
        stud_depth = 140 if stud_type_list[i] == '2x6' else 89
        cr = factored_compressive_resistance(
            no_of_stud_list[i], 
            stud_depth, 
            stud_height_mm[i]
        )
        cr_list[i] = cr




    L_c_plates = np.full(no_of_storey, 3 * 38)
    Cf_list = np.array(Cf_list)
    eperp_list = np.array(eperp_list)
    Ac_list = np.array(Ac_list)
    
    # OPTIMIZATION: Vectorized calculation
    d_a_list = (Tf_list / tr_values) * deflections_mm + seating_increments_mm + \
               (Cf_list * 1000 / (eperp_list * Ac_list)) * L_c_plates
    D_wall_anchorage_list = (H_i_list_mm / L_i_list_mm) * d_a_list

    # Bottom rotation deflection (OPTIMIZED - vectorized where possible)
    theta_list = (np.array(M_cumulative) * H_i_list_mm) / EI_tr_list + \
                 (V_i_list_N * H_i_list_mm**2) / (2 * EI_tr_list)
    theta_cumsum = np.cumsum(theta_list[::-1])[::-1]

    # OPTIMIZATION: Vectorized calculation
    alpha_list = d_a_list / L_i_list_mm
    alpha_cumsum = np.cumsum(alpha_list[::-1])[::-1]

    D_rotation_bottom_list = H_i_list_mm * (theta_cumsum + alpha_cumsum)

    # Total deflection (OPTIMIZATION: Vectorized)
    D_total_list = D_bending_list + D_panel_shear_list + D_nail_slip + \
                   D_wall_anchorage_list + D_rotation_bottom_list



    # ------------------------------------------------------------------------------
    # All output to Excel (Dynamic Ranges)
    # ------------------------------------------------------------------------------

    def get_excel_range(col_letter, start_row, num_rows):
        end_row = start_row + num_rows - 1
        return f"{col_letter}{start_row}:{col_letter}{end_row}"

    # Dynamic ranges
    load_summary_start = 27
    vr_table_start = 41
    conn_table_start = 129

    # OPTIMIZATION: Batch write operations - xlwings is faster with transpose
    ws.range(get_excel_range('E', load_summary_start, no_of_storey)).options(transpose=True).value = Cumulative_force_list.tolist()
    ws.range(get_excel_range('F', load_summary_start, no_of_storey)).options(transpose=True).value = ve_list.tolist()
    ws.range(get_excel_range('I', load_summary_start, no_of_storey)).options(transpose=True).value = shear_wall_length_list.tolist()
    ws.range(get_excel_range('J', load_summary_start, no_of_storey)).options(transpose=True).value = dead_load_cum.tolist()
    ws.range(get_excel_range('K', load_summary_start, no_of_storey)).options(transpose=True).value = live_load_cum.tolist()
    ws.range(get_excel_range('L', load_summary_start, no_of_storey)).options(transpose=True).value = Moment_Lists.tolist()
    ws.range(get_excel_range('M', load_summary_start, no_of_storey)).options(transpose=True).value = Tf_list.tolist()
    ws.range(get_excel_range('N', load_summary_start, no_of_storey)).options(transpose=True).value = Cf_list.tolist()

    # Shear capacity Vr values
    ws.range(get_excel_range('I', vr_table_start, no_of_storey)).options(transpose=True).value = v_rs_govern_array.tolist()
    ws.range(get_excel_range('O', vr_table_start, no_of_storey)).options(transpose=True).value = tr_values.tolist()
    ws.range(get_excel_range('P', vr_table_start, no_of_storey)).options(transpose=True).value = Tf_list.tolist()
    ws.range(get_excel_range('T', vr_table_start, no_of_storey)).options(transpose=True).value = cr_list.tolist()
    ws.range(get_excel_range('U', vr_table_start, no_of_storey)).options(transpose=True).value = Cf_list.tolist()


    # --------------------------------------------------------------------
    # --- Optionally, write the results back to Excel ---
    # --------------------------------------------------------------------


    optional_output_start = 40

    ws.range(get_excel_range("AQ", optional_output_start, no_of_storey)).options(transpose=True).value = epar_list.tolist()
    ws.range(get_excel_range("AR", optional_output_start, no_of_storey)).options(transpose=True).value = eperp_list.tolist()
    ws.range(get_excel_range("AT", optional_output_start, no_of_storey)).options(transpose=True).value = Ac_list.tolist()


    # --------------------------------------------------------------------
    # --- Copy the values used by the analysis to the next table ---
    # --------------------------------------------------------------------


    input_summary_start = 50

    ws.range(get_excel_range("C", input_summary_start, no_of_storey)).options(transpose=True).value = panel_type_list.tolist()
    ws.range(get_excel_range("D", input_summary_start, no_of_storey)).options(transpose=True).value = panel_thickness_list.tolist()
    ws.range(get_excel_range("E", input_summary_start, no_of_storey)).options(transpose=True).value = panel_side_list.tolist()
    ws.range(get_excel_range("F", input_summary_start, no_of_storey)).options(transpose=True).value = nail_length_list.tolist()
    ws.range(get_excel_range("G", input_summary_start, no_of_storey)).options(transpose=True).value = nail_diameter_list.tolist()
    ws.range(get_excel_range("H", input_summary_start, no_of_storey)).options(transpose=True).value = nail_spacing_list.tolist()

    ws.range(get_excel_range("I", input_summary_start, no_of_storey)).options(transpose=True).value = v_rs_govern_array.tolist()

    ws.range(get_excel_range("L", input_summary_start, no_of_storey)).options(transpose=True).value = holddown_type_list.tolist()
    ws.range(get_excel_range("M", input_summary_start, no_of_storey)).options(transpose=True).value = holddown_model_list.tolist()
    ws.range(get_excel_range("N", input_summary_start, no_of_storey)).options(transpose=True).value = holddown_quantity_list.tolist()
    ws.range(get_excel_range("O", input_summary_start, no_of_storey)).options(transpose=True).value = tr_values.tolist()
    ws.range(get_excel_range("P", input_summary_start, no_of_storey)).options(transpose=True).value = Tf_list.tolist()

    ws.range(get_excel_range("R", input_summary_start, no_of_storey)).options(transpose=True).value = stud_type_list.tolist()
    ws.range(get_excel_range("S", input_summary_start, no_of_storey)).options(transpose=True).value = no_of_stud_list.tolist()
    ws.range(get_excel_range("T", input_summary_start, no_of_storey)).options(transpose=True).value = cr_list.tolist()
    ws.range(get_excel_range("U", input_summary_start, no_of_storey)).options(transpose=True).value = Cf_list.tolist()


    # --------------------------------------------------------------------
    # --- ATS system component summary ---
    # --------------------------------------------------------------------

    
    ats_summary_start = 94

    ws.range(get_excel_range("D", ats_summary_start, no_of_storey)).options(transpose=True).value = holddown_type_list.tolist()
    ws.range(get_excel_range("E", ats_summary_start, no_of_storey)).options(transpose=True).value = holddown_model_list.tolist()
    ws.range(get_excel_range("F", ats_summary_start, no_of_storey)).options(transpose=True).value = holddown_quantity_list.tolist()
    ws.range(get_excel_range("G", ats_summary_start, no_of_storey)).options(transpose=True).value = tr_values.tolist()
    ws.range(get_excel_range("H", ats_summary_start, no_of_storey)).options(transpose=True).value = Tf_list.tolist()

    ws.range(get_excel_range("M", ats_summary_start, no_of_storey)).options(transpose=True).value = bp_factored_resistances.tolist()
    ws.range(get_excel_range("O", ats_summary_start, no_of_storey)).options(transpose=True).value = seating_increments_mm.tolist()
    ws.range(get_excel_range("P", ats_summary_start, no_of_storey)).options(transpose=True).value = deflections_mm.tolist()


    # ------------------------------
    # Deflection Summary Table
    # ------------------------------
    deflection_start_row = 82

    # 1. Deflection due to bending
    ws.range(get_excel_range("D", deflection_start_row, no_of_storey)).options(transpose=True).value = M_cumulative
    ws.range(get_excel_range("E", deflection_start_row, no_of_storey)).options(transpose=True).value = EI_tr_list.tolist()
    ws.range(get_excel_range("F", deflection_start_row, no_of_storey)).options(transpose=True).value = D_bending_list.tolist()

    # 2. Deflection due to panel shear
    ws.range(get_excel_range("G", deflection_start_row, no_of_storey)).options(transpose=True).value = bv_list.tolist()
    ws.range(get_excel_range("H", deflection_start_row, no_of_storey)).options(transpose=True).value = D_panel_shear_list.tolist()

    # 3. Deflection due to nail slip
    ws.range(get_excel_range("I", deflection_start_row, no_of_storey)).options(transpose=True).value = v_s_list.tolist()
    ws.range(get_excel_range("J", deflection_start_row, no_of_storey)).options(transpose=True).value = en_list.tolist()
    ws.range(get_excel_range("K", deflection_start_row, no_of_storey)).options(transpose=True).value = D_nail_slip.tolist()

    # 4. Deflection due to wall anchorage
    ws.range(get_excel_range("L", deflection_start_row, no_of_storey)).options(transpose=True).value = seating_increments_mm.tolist()
    ws.range(get_excel_range("M", deflection_start_row, no_of_storey)).options(transpose=True).value = deflections_mm.tolist()
    ws.range(get_excel_range("N", deflection_start_row, no_of_storey)).options(transpose=True).value = d_a_list.tolist()
    ws.range(get_excel_range("O", deflection_start_row, no_of_storey)).options(transpose=True).value = D_wall_anchorage_list.tolist()

    # 5. Deflection due to rotation
    ws.range(get_excel_range("P", deflection_start_row, no_of_storey)).options(transpose=True).value = theta_cumsum.tolist()
    ws.range(get_excel_range("Q", deflection_start_row, no_of_storey)).options(transpose=True).value = alpha_cumsum.tolist()
    ws.range(get_excel_range("R", deflection_start_row, no_of_storey)).options(transpose=True).value = D_rotation_bottom_list.tolist()

    # Total deflection and wall height
    ws.range(get_excel_range("S", deflection_start_row, no_of_storey)).options(transpose=True).value = D_total_list.tolist()
    ws.range(get_excel_range("T", deflection_start_row, no_of_storey)).options(transpose=True).value = (shear_wall_height_list * 1000).tolist()

    # Drift ratio
    ws.range(get_excel_range("U", deflection_start_row, no_of_storey)).options(transpose=True).value = (D_total_list / (shear_wall_height_list * 1000)).tolist()

    # ----------------------------------------
    # Shear clips and nail spacing data table
    # ----------------------------------------
    clip_start_row = 69

    ws.range(get_excel_range("D", clip_start_row, no_of_storey)).options(transpose=True).value = ve_list.tolist()
    ws.range(get_excel_range("F", clip_start_row, no_of_storey)).options(transpose=True).value = factored_resistance_values.tolist()
    ws.range(get_excel_range("G", clip_start_row, no_of_storey)).options(transpose=True).value = (factored_resistance_values / ve_list * 1000).tolist()

    end_time = time.perf_counter()
    runtime_sec = end_time - start_time

    # Write runtime to Excel cell K101
    ws['K101'].value = round(runtime_sec, 3)  # seconds
    
    wb.close