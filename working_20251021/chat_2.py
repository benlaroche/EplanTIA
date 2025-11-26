# build_compact.py
import math, uuid, re, xml.dom.minidom, xml.sax.saxutils as xesc
from pathlib import Path
import pandas as pd

# ======================== #
# Config / constants
# ======================== #
BASE = Path(__file__).resolve().parent
EPLAN_XLSX   = BASE / "eplan_export_2.xlsx"
HWMAP_XLSX   = BASE / "hardware_map.xlsx"
OUT_TABLE    = BASE / "generated_table.csv"
OUT_AML      = BASE / "generated_project.aml"

# Column names (exact, to match your files/templates)
FD_TAG  = "full device tag"
ST_ID   = "station id"
CPU     = "cpu name"
SLOT    = "slot number"
PART    = "part number"
EPLANID = "eplan type identifier"
TPL     = "template"

IN_LEN  = "{{INPUT ADDRESS LENGTH}}"
OUT_LEN = "{{OUTPUT ADDRESS LENGTH}}"
IN_ADDR = "{{INPUT ADDRESS}}"
OUT_ADDR= "{{OUTPUT ADDRESS}}"
IN_DT   = "{{INPUT PLC TAG DATA TYPE}}"
OUT_DT  = "{{OUTPUT PLC TAG DATA TYPE}}"
IN_TAGA = "{{INPUT PLC TAG ADDRESS}}"
OUT_TAGA= "{{OUTPUT PLC TAG ADDRESS}}"
IN_TAGN = "{{INPUT PLC TAG NAME}}"
OUT_TAGN= "{{OUTPUT PLC TAG NAME}}"
TID     = "{{TYPE IDENTIFIER}}"
TID1    = "{{TYPE IDENTIFIER 1}}"
PT_CMNT = "plc tag comment"

SUBNET_NO = "{{SUBNET NUMBER}}"
SUBNET_ID = "{{SUBNET UUID}}"
NODE_LN   = "{{NODE LINK NUMBER}}"
NODE_ID   = "{{NODE UUID}}"
IF_LN     = "{{INTERFACE LINK NUMBER}}"
IF_ID     = "{{INTERFACE UUID}}"
IOSYS_ID  = "{{IO SYSTEM UUID}}"

# ======================== #
# Small helpers
# ======================== #
def even_bytes(bitlen:int)->int:
    """Pad bit-length to an even # of bytes (same as your get_address)."""
    b = math.ceil(int(bitlen)/8)
    return b + (b % 2)

def format_addr(dtype:str, addr)->str:
    pref = {
        'Byte':'B','SInt':'B','USInt':'B',
        'Word':'W','Int':'W','UInt':'W',
        'DWord':'D','DInt':'D','UDInt':'D','Real':'D',
    }.get(str(dtype))
    return str(float(addr)) if pref is None else f"{pref}{int(float(addr))}"

def next_plc_addr(channel:int, dtype:str, start):
    """Preserves your original Bool behavior (no bit modulo rollover)."""
    groups = {
        1:['Byte','SInt','USInt'],
        2:['Word','Int','UInt'],
        4:['DWord','DInt','UDInt','Real'],
        8:['LWord','LInt','ULInt','LReal'],
    }
    if str(dtype) == 'Bool':
        ch, base = int(channel), int(float(start))
        return float(f"{base + (1 if ch>=8 else 0)}.{ch}")
    width = next((w for w,ts in groups.items() if dtype in ts), None)
    return int(int(float(start)) + int(channel)*width) if width else start

def ch_suffix(val)->str:
    if pd.isna(val): return ""
    try: return f"_{int(val)}"
    except: return ""

def read(path:str)->str:
    return (BASE / path).read_text(encoding="utf-8")

def repl_many(txt:str, mapping:dict)->str:
    for k,v in mapping.items(): txt = txt.replace(k, v)
    return txt

# Cache common templates
TPL_PROJECT              = read("commonTemplates/project.xml")
TPL_PLC_TABLE           = read("commonTemplates/plc_tag_table.xml")
TPL_ADDR_INOUT          = read("commonTemplates/address_inputOutput.xml")
TPL_ADDR_IN             = read("commonTemplates/address_input.xml")
TPL_ADDR_OUT            = read("commonTemplates/address_output.xml")
TPL_PLC_IN              = read("commonTemplates/plcTag_input.xml")
TPL_PLC_OUT             = read("commonTemplates/plcTag_output.xml")
TPL_LINK_IFACE_IOSYS    = read("commonTemplates/project_link_interfaceToIoSystem.xml")
TPL_LINK_NODE_SUBNET    = read("commonTemplates/project_link_nodeToSubnet.xml")
TPL_SUBNET              = read("commonTemplates/project_subnet.xml")

# ======================== #
# IO / validation
# ======================== #
eplan = pd.read_excel(EPLAN_XLSX)
hmap  = pd.read_excel(HWMAP_XLSX)

req_export = [FD_TAG, ST_ID, CPU, SLOT, PART, EPLANID]
miss = [c for c in req_export if c not in eplan.columns]
if miss: raise ValueError(f"eplan_export.xlsx missing columns: {miss}")

req_hw = [EPLANID, PART, TPL, TID, TID1, IN_LEN, OUT_LEN, IN_DT, OUT_DT]
miss = [c for c in req_hw if c not in hmap.columns]
if miss: raise ValueError(f"hardware_map.xlsx missing columns: {miss}")

# ======================== #
# Join: type-id first, fallback to part #
# ======================== #
type_join = eplan.merge(
    hmap.drop(columns=PART, errors="ignore").dropna(subset=[EPLANID]),
    on=EPLANID, how="left", indicator=True
)
matched = type_join[type_join["_merge"]=="both"]

unmatched_idx = type_join[type_join["_merge"]=="left_only"].index
unmatched     = eplan.loc[unmatched_idx]
part_join = unmatched.merge(
    hmap.drop(columns=[EPLANID], errors="ignore"),
    on=PART, how="left", indicator=True
).set_index(unmatched.index)

df = pd.concat([part_join, matched]).sort_index().drop(columns="_merge")
df["part number missing"] = ~df[PART].isin(hmap[PART])
df["requires manual configuration"] = ~df[EPLANID].isin(hmap[EPLANID])
if IN_LEN in df:  df[IN_LEN]  = df[IN_LEN].astype("Int64")
if OUT_LEN in df: df[OUT_LEN] = df[OUT_LEN].astype("Int64")

# ======================== #
# Builders
# ======================== #
def build_addr_block(rowi:int, in_head:int, out_head:int):
    """Return (address_xml, new_in_head, new_out_head). Updates df[IN_ADDR]/[OUT_ADDR]."""
    in_len  = df.at[rowi, IN_LEN]
    out_len = df.at[rowi, OUT_LEN]
    if not pd.isna(in_len) and not pd.isna(out_len):
        df.at[rowi, IN_ADDR]  = str(int(in_head))
        df.at[rowi, OUT_ADDR] = str(int(out_head))
        addr = repl_many(TPL_ADDR_INOUT, {
            IN_ADDR: df.at[rowi, IN_ADDR],  "{{INPUT ADDRESS LENGTH}}": str(int(in_len)),
            OUT_ADDR:df.at[rowi, OUT_ADDR], "{{OUTPUT ADDRESS LENGTH}}": str(int(out_len)),
        })
        return addr, in_head + even_bytes(int(in_len)), out_head + even_bytes(int(out_len))
    if not pd.isna(in_len):
        df.at[rowi, IN_ADDR] = str(int(in_head))
        addr = repl_many(TPL_ADDR_IN, {IN_ADDR: df.at[rowi, IN_ADDR], "{{INPUT ADDRESS LENGTH}}": str(int(in_len))})
        return addr, in_head + even_bytes(int(in_len)), out_head
    if not pd.isna(out_len):
        df.at[rowi, OUT_ADDR] = str(int(out_head))
        addr = repl_many(TPL_ADDR_OUT, {OUT_ADDR: df.at[rowi, OUT_ADDR], "{{OUTPUT ADDRESS LENGTH}}": str(int(out_len))})
        return addr, in_head, out_head + even_bytes(int(out_len))
    return "", in_head, out_head

def add_plctags(rowi:int, grp0:int|None, grp_first:int|None, tags_in:str, tags_out:str):
    """Compute and append PLC tag XML for a row. Returns (tags_in, tags_out)."""
    if not pd.isna(df.at[rowi, IN_LEN]):
        start = df.at[grp_first, IN_ADDR] if grp_first is not None else df.at[rowi, IN_ADDR]
        addr  = next_plc_addr(grp0 or 0, df.at[rowi, IN_DT], start)
        df.at[rowi, IN_TAGA] = format_addr(df.at[rowi, IN_DT], addr)
        df.at[rowi, IN_TAGN] = f"{df.at[rowi, FD_TAG]}{ch_suffix(df.at[rowi, 'channel'])}_IN"
        tags_in += repl_many(TPL_PLC_IN, {
            "{{INPUT PLC TAG ADDRESS}}": df.at[rowi, IN_TAGA],
            "{{INPUT PLC TAG NAME}}":   df.at[rowi, IN_TAGN],
            "{{INPUT PLC TAG DATA TYPE}}": str(df.at[rowi, IN_DT]),
            "{{PLC TAG COMMENT}}": xesc.escape(str(df.at[rowi, PT_CMNT])) if PT_CMNT in df.columns else "",
        })
    if not pd.isna(df.at[rowi, OUT_LEN]):
        start = df.at[grp_first, OUT_ADDR] if grp_first is not None else df.at[rowi, OUT_ADDR]
        addr  = next_plc_addr(grp0 or 0, df.at[rowi, OUT_DT], start)
        df.at[rowi, OUT_TAGA] = format_addr(df.at[rowi, OUT_DT], addr)
        df.at[rowi, OUT_TAGN] = f"{df.at[rowi, FD_TAG]}{ch_suffix(df.at[rowi, 'channel'])}_OUT"
        tags_out += repl_many(TPL_PLC_OUT, {
            "{{OUTPUT PLC TAG ADDRESS}}": df.at[rowi, OUT_TAGA],
            "{{OUTPUT PLC TAG NAME}}":   df.at[rowi, OUT_TAGN],
            "{{OUTPUT PLC TAG DATA TYPE}}": str(df.at[rowi, OUT_DT]),
            "{{PLC TAG COMMENT}}": xesc.escape(str(df.at[rowi, PT_CMNT])) if PT_CMNT in df.columns else "",
        })
    return tags_in, tags_out

# ======================== #
# Project assembly
# ======================== #
project_devices, project_subnets, project_links = "", "", ""
link_no, subnet_no = 1, 1

for i_cpu, r_cpu in df[df[CPU].isna()].iterrows():
    plc_tables = ""
    # IDs for CPU
    df.loc[i_cpu, SUBNET_NO] = subnet_no; subnet_no += 1
    df.loc[i_cpu, SUBNET_ID] = str(uuid.uuid4())
    df.loc[i_cpu, NODE_LN]   = link_no; link_no += 1
    df.loc[i_cpu, NODE_ID]   = str(uuid.uuid4())
    df.loc[i_cpu, IF_LN]     = link_no; link_no += 1
    df.loc[i_cpu, IOSYS_ID]  = str(uuid.uuid4())

    # CPU template
    cpu_xml = repl_many(read(df.at[i_cpu, TPL]), {
        "{{DEVICE DT}}": df.at[i_cpu, FD_TAG],
        "{{STATION ID}}": df.at[i_cpu, ST_ID],
        "{{NODE UUID}}":  df.at[i_cpu, NODE_ID],
        "{{IO SYSTEM UUID}}": df.at[i_cpu, IOSYS_ID],
        TID:  str(df.at[i_cpu, TID]),
        TID1: str(df.at[i_cpu, TID1]),
    })

    in_head = out_head = 0
    tags_in = tags_out = ""
    modules_xml = ""

    # CPU-attached modules
    if "<!-- @slot:MODULES-->" in cpu_xml:
        groups = df[(df[CPU]==r_cpu[FD_TAG]) & (df[ST_ID]==r_cpu[FD_TAG])].groupby(SLOT)
        idx_in_group = groups.cumcount()
        for _, g in groups:
            first_idx = g.index[0]
            addr_xml, in_head, out_head = build_addr_block(first_idx, in_head, out_head)
            mod_xml = repl_many(read(df.at[first_idx, TPL]), {
                "{{DEVICE DT}}": df.at[first_idx, FD_TAG],
                TID: str(df.at[first_idx, TID]),
                "{{SLOT NUMBER}}": str(int(df.at[first_idx, SLOT])),
                "<!-- @slot:ADDRESS-->": addr_xml,  # will be in place after replace
            })
            mod_xml = mod_xml.replace("<!-- @slot:ADDRESS-->", addr_xml)
            modules_xml += mod_xml

            # per-row plc tags in the group
            for ridx, _ in g.iterrows():
                tags_in, tags_out = add_plctags(ridx, int(idx_in_group.loc[ridx]), first_idx, tags_in, tags_out)

        cpu_xml = cpu_xml.replace("<!-- @slot:MODULES-->", modules_xml)
        plc_tables += repl_many(TPL_PLC_TABLE, {"{{STATION ID}}": df.at[i_cpu, ST_ID], "<!-- @slot:PLC_TAGS-->": tags_in+tags_out})

    # Stations belonging to CPU
    stations = df[(df[CPU]==r_cpu[FD_TAG]) & (df[ST_ID]!=r_cpu[FD_TAG])].groupby(ST_ID)
    for _, g in stations:
        first = g.index[0]
        # IDs for station head row
        df.loc[first, NODE_LN] = link_no; link_no += 1
        df.loc[first, NODE_ID] = str(uuid.uuid4())
        df.loc[first, SUBNET_ID] = df.at[i_cpu, SUBNET_ID]
        df.loc[first, IF_LN]   = link_no; link_no += 1
        df.loc[first, IF_ID]   = str(uuid.uuid4())
        df.loc[first, IOSYS_ID]= df.at[i_cpu, IOSYS_ID]

        st_xml = repl_many(read(df.at[first, TPL]), {
            "{{DEVICE DT}}": df.at[first, FD_TAG],
            "{{STATION ID}}": df.at[first, ST_ID],
            "{{INTERFACE UUID}}": df.at[first, IF_ID],
            "{{NODE UUID}}": df.at[first, NODE_ID],
            TID: str(df.at[first, TID]),
            TID1: str(df.at[first, TID1]) if not pd.isna(df.at[first, TID1]) else TID1,
        })

        # address + tags for first row
        addr_xml, in_head, out_head = build_addr_block(first, in_head, out_head)
        if addr_xml: st_xml = st_xml.replace("<!-- @slot:ADDRESS-->", addr_xml)
        tags_in, tags_out = add_plctags(first, 0, None, "", "")

        # with or without MODULES slot
        if "<!-- @slot:MODULES-->" in st_xml:
            groups2 = g.iloc[1:].groupby(SLOT)
            idx2 = groups2.cumcount()
            mods = ""
            for _, gg in groups2:
                first_m = gg.index[0]
                a2, in_head, out_head = build_addr_block(first_m, in_head, out_head)
                mxml = repl_many(read(df.at[first_m, TPL]), {
                    "{{DEVICE DT}}": df.at[first_m, FD_TAG],
                    TID: str(df.at[first_m, TID]),
                    "{{SLOT NUMBER}}": str(int(df.at[first_m, SLOT])),
                    "<!-- @slot:ADDRESS-->": a2,
                }).replace("<!-- @slot:ADDRESS-->", a2)
                mods += mxml
                for ridx, _ in gg.iterrows():
                    tags_in, tags_out = add_plctags(ridx, int(idx2.loc[ridx]), first_m, tags_in, tags_out)
            st_xml = st_xml.replace("<!-- @slot:MODULES-->", mods)
        else:
            for ridx, r in g.iloc[1:].iterrows():
                a3, in_head, out_head = build_addr_block(ridx, in_head, out_head)
                if a3: st_xml = st_xml.replace("<!-- @slot:ADDRESS-->", a3, 1)
                if not pd.isna(r[TID1]): st_xml = st_xml.replace(TID1, str(df.at[ridx, TID1]), 1)
                tags_in, tags_out = add_plctags(ridx, 0, None, tags_in, tags_out)

        plc_tables += repl_many(TPL_PLC_TABLE, {"{{STATION ID}}": df.at[first, ST_ID], "<!-- @slot:PLC_TAGS-->": tags_in+tags_out})
        project_devices = st_xml + project_devices

        # links
        project_links = (
            repl_many(TPL_LINK_NODE_SUBNET, { "{{NODE LINK NUMBER}}": str(df.at[first, NODE_LN]), "{{NODE UUID}}": df.at[first, NODE_ID], "{{SUBNET UUID}}": df.at[first, SUBNET_ID] })
            + repl_many(TPL_LINK_IFACE_IOSYS, { "{{INTERFACE LINK NUMBER}}": str(df.at[first, IF_LN]), "{{INTERFACE UUID}}": df.at[first, IF_ID], "{{IO SYSTEM UUID}}": str(df.at[first, IOSYS_ID]) })
        ) + project_links

    # subnet, cpu plc tables, cpu link
    project_subnets += repl_many(TPL_SUBNET, {SUBNET_ID: df.at[i_cpu, SUBNET_ID], SUBNET_NO: str(subnet_no)})
    project_devices  = cpu_xml.replace("<!-- @slot:PLC_TAG_TABLES-->", plc_tables) + project_devices
    project_links   += repl_many(TPL_LINK_NODE_SUBNET, { "{{NODE LINK NUMBER}}": str(df.at[i_cpu, NODE_LN]), "{{NODE UUID}}": df.at[i_cpu, NODE_ID], "{{SUBNET UUID}}": df.at[i_cpu, SUBNET_ID] })

# Final project
project = (TPL_PROJECT
           .replace("<!-- @slot:SUBNETS-->", project_subnets)
           .replace("<!-- @slot:DEVICES-->", project_devices)
           .replace("<!-- @slot:LINKS-->", project_links))
while "{{NEW UUID}}" in project:
    project = project.replace("{{NEW UUID}}", str(uuid.uuid4()), 1)

# Outputs
df.to_csv(OUT_TABLE, index=False)
xml = xml.dom.minidom.parseString(project).toprettyxml(indent="  ")
xml = re.sub(r"^\s*$\n", "", xml, flags=re.MULTILINE).replace("\ufeff", "")
OUT_AML.write_text(xml, encoding="utf-8")
