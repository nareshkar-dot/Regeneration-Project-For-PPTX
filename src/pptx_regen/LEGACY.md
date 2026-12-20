# Historical single-deck modules

This package contains the earlier `central_banking.pptx`-specific extraction/regeneration implementation. It is retained for audit/history only and is not used by the universal command line or pipeline.

For new inputs, use `main.py` and `src/pptx_engine/`. The generic engine creates a hash-isolated workspace with its own `src/pptx_engine/` copy, metadata, media, generated slide modules, and output. Do not import the fixed-deck metadata or quality checks here for arbitrary presentations.
