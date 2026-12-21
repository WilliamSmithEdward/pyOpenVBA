# The ClamAV engine the malware scan runs, pinned by digest;
# update-images.yml proposes new releases and rebuilds. The image carries a
# copy of the signatures, but freshclam brings them up to date on every
# run, and the report records the database version it scanned with.
FROM clamav/clamav:1.5.5@sha256:46eb6eaa5c37f92e472b9347090a5bb09f6d2ed57a0fce36af0843ddea98eddd
