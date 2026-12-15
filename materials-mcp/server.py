"""Read-only stdio bridge to the local Materials Comparison app."""
import os
import sys

from pathlib import Path
from typing import Literal
from mcp.server.fastmcp import FastMCP
import pandas as pd

root = Path(__file__).resolve().parent
os.environ["MPLCONFIGDIR"] = str(root / ".cache/mpl")
os.environ["XDG_CACHE_HOME"] = str(root / ".cache")
app = Path(os.getenv("MATERIALS_APP", root.parent))
sys.path.insert(0, str(app.resolve()))
from logic.mechanical_properties import compute_summary, score_process_paths, attach_quality_index

mcp = FastMCP("Synthetic steel lab")
Grade = Literal["DP780", "DP980"]
Supplier = Literal["Atlas", "Birch", "Cedar"]
cols = ["YP (MPa)", "TS (MPa)", "El %"]
bands = {"DP780": [(420,550),(780,900),(14,25)],
         "DP980": [(550,750),(980,1130),(10,20)]}
data = pd.read_csv(root / "synthetic.csv")
if data[cols].isna().any().any() or data.duplicated(["grade","supplier","sample"]).any():
    raise ValueError("Missing measurement or duplicate sample")

def samples(grade, supplier):
    frame = data[(data.grade == grade) & (data.supplier == supplier)]
    if frame.empty:
        raise ValueError("No synthetic samples")
    return frame.set_index("sample")[cols].astype(float)

@mcp.tool()
def catalog() -> dict[str, object]:
    """List synthetic grades, suppliers, and fictional inclusive demo limits. Never use for qualification."""
    return dict(synthetic=True, suppliers=sorted(data.supplier.unique().tolist()),
                limits={g:dict(zip(cols,b)) for g,b in bands.items()})

@mcp.tool()
def compare_grades(supplier: Supplier) -> dict[str, object]:
    """Compare both synthetic grades for one supplier using the app's summary statistics."""
    return dict(synthetic=True, summaries=[compute_summary(samples(g,supplier),g) for g in bands])

@mcp.tool()
def rank_suppliers(grade: Grade) -> dict[str, object]:
    """App QualityIndex and all out-of-band samples. Score alone does not indicate compliance."""
    limits = {c:dict(min=l,max=u) for c,(l,u) in zip(cols,bands[grade])}
    frames = {s:samples(grade,s) for s in catalog()["suppliers"]}
    ranking,_ = score_process_paths(frames,limits,use_reference_band=False)
    scores = attach_quality_index(ranking)
    rows = []
    for _,r in scores.iterrows():
        s = r["Process Path"]
        flags = []
        for i,row in frames[s].iterrows():
            for c,b in limits.items():
                if not b["min"] <= row[c] <= b["max"]:
                    flags.append(dict(sample=i,property=c,value=float(row[c]),limits=b))
        rows.append(dict(supplier=s,quality_index=float(r.QualityIndex),samples=len(frames[s]),exceptions=flags))
    return dict(synthetic=True,grade=grade,ranking=rows)

if __name__ == "__main__":
    mcp.run(transport="stdio")
