@echo off
a:
cd \
for %%c in ("FABINCCA01*.crt") do certutil -dspublish -f "%%c" RootCA 
for %%c in ("FABINCCA02*.crt") do certutil -dspublish -f "%%c" SubCA 
for %%c in ("Fabrikam Corporate Root*.crl") do certutil -dspublish -f "%%c"
for %%c in ("Fabrikam Corporate Policy*.crl") do certutil -dspublish -f "%%c"
gpupdate /force
