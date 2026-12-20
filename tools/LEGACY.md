# Historical utilities

`generate_slide_modules.py`, `validate_recreated_pptx.py`, and `write_quality_report.py` are retained from the original central-banking-only project. They are not called by the universal `main.py` commands. `visual_compare_phase5.py` is the exception: it now forwards to the generic comparator and requires explicit source, recreated, and report paths.
