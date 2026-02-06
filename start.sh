#!/bin/bash
echo "Activating Python environment..."
# Activate Python environment
source ./myenv/Scripts/activate


echo "Server is running..."

python ./index.py
