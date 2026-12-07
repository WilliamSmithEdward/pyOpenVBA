# The ClamAV engine the malware scan runs, pinned by digest;
# update-images.yml proposes new releases and rebuilds. The image carries a
# copy of the signatures, but freshclam brings them up to date on every
# run, and the report records the database version it scanned with.
FROM clamav/clamav:1.5.5@sha256:cc5dfc094ba3afcec914ce00a860e9263d24ac6625131fc69c943cdd2bae5f56
