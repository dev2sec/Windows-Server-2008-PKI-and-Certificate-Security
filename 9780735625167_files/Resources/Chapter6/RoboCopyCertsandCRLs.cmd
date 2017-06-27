@echo off
F:
net use \\FABWEB01.fabrikam.com 
robocopy F: \\ FABWEB01.fabrikam.com\certenroll$ *.crt *.crl /R:5 /W:5 /V /LOG:UpdateCrlLog.txt
net use \\FABWEB01.fabrikam.com /d
