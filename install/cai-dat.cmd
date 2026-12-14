@echo off
rem Bam dup de cai add-in TPM Tender MEP cho Excel (can mang).
powershell -NoProfile -ExecutionPolicy Bypass -Command "[Net.ServicePointManager]::SecurityProtocol='Tls12'; irm https://phuon140100.github.io/tpm-tender-mep/install/cai-dat.ps1 | iex"
pause
