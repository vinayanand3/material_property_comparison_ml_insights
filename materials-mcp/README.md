# Synthetic steel MCP demo

From the repository root, install Python dependencies with uv, then run the tests and interactive client.

    cd materials-mcp
    uv venv --python 3.13
    uv pip install -r requirements.txt

    .venv/bin/python client.py --test
    .venv/bin/python client.py

At the interactive prompt, enter one line at a time.

    catalog
    rank_suppliers {"grade":"DP980"}
    compare_grades {"supplier":"Cedar"}
    quit

The client speaks MCP over stdio. It has no embedded LLM. For an AI host, register the absolute path to .venv/bin/python as the command and the absolute path to server.py as its only argument. Ask “Rank DP980 suppliers, flag any failed samples, then compare the top supplier's two grades.” No API key is required by the server.

The adapter imports compute_summary, score_process_paths and attach_quality_index from ../logic/mechanical_properties.py. Set MATERIALS_APP to another trusted compatible checkout if needed. Rebuild with uv venv --python 3.13 and uv pip install -r requirements.txt. The app source is required.

All 18 samples, names and inclusive ranges are invented. Each supplier represents one process path per grade. Equal property weights, default scoring terms and no reference-band multiplier. The index is a comparative score, not a pass percentage. Check individual exceptions separately. No engineering approvals, customer data, file selection or write tools. Only mechanical properties are included.

In the synthetic demo, Cedar led DP980 at 98.6. Birch scored 92.3 but B3 measured 9% elongation against a fictional 10% minimum. Atlas scored 81.9 with no exceptions. Cedar mean tensile strength rose from 860 to 1050 MPa while mean elongation stayed at 15%.
