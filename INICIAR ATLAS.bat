@echo off
chcp 65001 >nul
title Atlas
cd /d "C:\CIP\Orquestrador\sistema"
start "" pyw -3.13 orquestrador_cip_v19.py %*
