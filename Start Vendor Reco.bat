@echo off
title Vendor Reco
python "%~dp0serve.py"
if errorlevel 1 pause
