@echo off
a:
cd \
for %%c in ("FABINCCA01*.crt") do certutil -addstore -f Root "%%c"
for %%c in ("Fabrikam Corporate Root*.crl") do certutil -addstore -f Root "%%c"
for %%c in ("FABINCCA02*.crt") do certutil -addstore -f CA "%%c"
for %%c in ("Fabrikam Corporate Policy*.crl") do certutil -addstore -f CA "%%c"
