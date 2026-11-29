
name: Build Windows EXE

on:
  workflow_dispatch:
  push:
    branches:
      - main

jobs:
  build:
    runs-on: windows-latest

    steps:
      - name: Checkout Repository
        uses: actions/checkout@v4

      - name: Setup Python
        uses: actions/setup-python@v5
        with:
          python-version: '3.11'

      - name: Install Dependencies
        run: |
          python -m pip install --upgrade pip
          pip install -r requirements.txt

      - name: Build EXE
        run: |
          pyinstaller --clean --onefile --windowed `
            --name Excel_Header_Converter `
            Excel_Header_Converter.py

      - name: Upload EXE Artifact
        uses: actions/upload-artifact@v4
        with:
          name: Excel_Header_Converter_Windows
          path: dist/Excel_Header_Converter.exe
          if-no-files-found: error
          retention-days: 30
