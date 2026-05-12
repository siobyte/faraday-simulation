import os
import subprocess

# 1. Start the Virtual Display (Crucial for the cloud server)
if 'DISPLAY' not in os.environ:
    os.environ['DISPLAY'] = ':99'
    try:
        subprocess.Popen(['Xvfb', ':99', '-screen', '0', '1024x768x24'])
    except:
        pass

import streamlit as st
import numpy as np
import pyvista as pv
from stpyvista import stpyvista

# 2. Page Configuration
st.set_page_config(page_title="Faraday Law Lab", layout="wide")
st.title("🧲 Faraday's Law of Induction")
st.caption("Interactive Physics Simulation for Thesis Research")

# 3. Physics Controls in Sidebar
st.sidebar.header("Parameters")
student_name = st.sidebar.text_input("Student Name", "Guest User")
N_turns = st.sidebar.slider("Number of Turns (N)", 1, 100, 50)
B_max = st.sidebar.slider("Peak B-Field (Tesla)", 0.1, 5.0, 1.0)
v_magnet = st.sidebar.slider("Magnet Velocity (m/s)", 0.1, 10.0, 2.0)

# 4. The 3D Simulation Window
st.subheader("3D View")
# We create the 3D scene exactly like your desktop code
plotter = pv.Plotter(window_size=[600, 400])
plotter.set_background("white")

# Create Coil (Standard Torus)
coil = pv.ParametricTorus(ring_radius=1.0, cross_section_radius=0.1)
plotter.add_mesh(coil, color="orange", label="Induction Coil")

# Create Magnet
magnet = pv.Cylinder(center=(0, 0, 2), direction=(0, 0, 1), radius=0.3, height=1.2)
plotter.add_mesh(magnet, color="red", label="Permanent Magnet")

# Add B-Field Lines (Visual indicators)
grid = pv.ImageData(dimensions=(3, 3, 3), spacing=(0.8, 0.8, 0.8), origin=(-0.8, -0.8, 1))
plotter.add_arrows(grid.points, np.tile([0, 0, -1], (grid.n_points, 1)), mag=0.4, color="blue")

# Render it to the Web
stpyvista(plotter)

# 5. The Faraday Math (Emulating your InductionApp logic)
st.subheader("Induced EMF Output")

# Time array
t = np.linspace(0, 5, 200)
# Faraday's Law: E = -N * (dPhi/dt)
# We simulate a magnet passing through the center
dist = v_magnet * (t - 2.5) 
# Simple model of flux change as magnet passes through
emf = -N_turns * B_max * (dist / (dist**2 + 1)**(1.5))

st.line_chart(emf)

st.info(f"Data recorded for {student_name}. Use the sidebar to adjust variables.")
