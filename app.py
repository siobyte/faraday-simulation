#app.py 
import streamlit as st
import os

# This bridge allows your desktop code to run in a web container
st.title("Faraday's Law Simulation")
st.write("Click the button below to launch the interactive simulation.")

if st.button("Launch Simulation"):
    os.system("python faraday_simulation.py")