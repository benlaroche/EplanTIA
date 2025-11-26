from __future__ import annotations

import math
import re
import uuid
import xml.dom.minidom
import xml.sax.saxutils as saxutils
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Optional, Tuple

import pandas as pd


# -----------------------------
# Paths (script folder)
# -----------------------------

BASE = Path(__file__).resolve().parent

INPUT_FILES = [
    "eplan_export_2.xlsx",
    "hardware_map.xlsx",
    "project.xml",
    "plc_tag_table.xml",
    "address_inputOutput.xml",
    "address_input.xml",
    "address_output.xml",
    "plcTag_input.xml",
    "plcTag_output.xml",
    "project_link_interfaceToIoSystem.xml",
    "project_link_nodeToSubnet.xml",
    "project_subnet.xml",
]

OUTPUT_TABLE = BASE / "generated_table.csv"
OUTPUT_AML = BASE / "generated_project.aml"


def check_required_files() -> None:
    missing = [f for f in INPUT_FILES if not (BASE / f).exists()]
    if missing:
        msg = "Missing required files in the script folder:\n  - " + "\n  - ".join(missing)
        raise FileNotFoundError(msg)


# -----------------------------
# Helpers
# -----------------------------

def new_uuid() -> str:
    return str(uuid.uuid4())


def even_byte_span(bit_length: int) -> int:
    if pd.isna(bit_length):
        return 0
    ceil_bytes = math.ceil(int(bit_length) / 8)
    return ceil_bytes + 1 if (ceil_bytes % 2) else ceil_bytes


PREFIX_DECIMAL_MAP: Dict[str, str] = {
    "Byte": "B", "SInt": "B", "USInt": "B",
    "Word": "W", "Int": "W", "UInt": "W",
    "DWord": "D", "DInt": "D", "UDInt": "D", "Real": "D",
}
BIT_GROUPS: Dict[int, Tuple[str, ...]] = {
    8: ("Byte", "SInt", "USInt"),
    16: ("Word", "Int", "UInt"),
    32: ("DWord", "DInt", "UDInt", "Real"),
    64: ("LWord", "LInt", "ULInt", "LReal"),
}


def format_address(datatype: str, plc_tag_address: float | int | str) -> str:
    prefix = PREFIX_DECIMAL_MAP.get(str(datatype))
    if prefix is None:
        return str(float(plc_tag_address))
    return f"{prefix}{int(float(plc_tag_address))}"


def next_plc_tag_address(channel_index: int, datatype: str, start_addr: float | int) -> float | int:
    if str(datatype) == "Bool":
        base = int(float(start_addr))
        bit = int(channel_index)
        return float(f"{base + (1 if bit >= 8 else 0)}.{bit}")
    bit_width: Optional[int] = None
    for bits, types in BIT_GROUPS.items():
        if datatype in types:
            bit_width = bits
            break
    if bit_width is not None:
        return int(int(float(start_addr)) + int(channel_index) * (bit_width // 8))
    return start_addr


def channel_suffix(channel: object) -> str:
    if pd.isna(channel):
        return ""
    try:
        return f"_{int(channel)}"
    except (ValueError, TypeError):
        return ""


def replace_many(template_text: str, mapping: Dict[str, str]) -> str:
    out = template_text
    for k, v in mapping.items():
        out = out.replace(k, v)
    return out


@dataclass(frozen=True)
class Templates:
    project: str
    plc_tag_table: str
    addr_inout: str
    addr_in: str
    addr_out: str
    tag_in: str
    tag_out: str
    link_iface_iosys: str
    link_node_subnet: str
    project_subnet: str

    @staticmethod
    def load(base: Path) -> "Templates":
        def read(name: str) -> str:
            return (base / name).read_text(encoding="utf-8")
        return Templates(
            project=read("project.xml"),
            plc_tag_table=read("plc_tag_table.xml"),
            addr_inout=read("address_inputOutput.xml"),
            addr_in=read("address_input.xml"),
            addr_out=read("address_output.xml"),
            tag_in=read("plcTag_input.xml"),
            tag_out=read("plcTag_output.xml"),
            link_iface_iosys=read("project_link_interfaceToIoSystem.xml"),
            link_node_subnet=read("project_link_nodeToSubnet.xml"),
            project_subnet=read("project_subnet.xml"),
        )


# -----------------------------
# Core builders (warning-free)
# -----------------------------

def make_address_block(tpl: Templates, df: pd.DataFrame, idx, input_addr: Optional[int], output_addr: Optional[int]):
    """Mutates df in-place via df.at; returns (addr_xml, input_addr, output_addr)."""
    addr_xml = ""
    in_len = df.at[idx, "{{INPUT ADDRESS LENGTH}}"]
    out_len = df.at[idx, "{{OUTPUT ADDRESS LENGTH}}"]

    if not pd.isna(in_len) and not pd.isna(out_len):
        assert input_addr is not None and output_addr is not None
        df.at[idx, "{{INPUT ADDRESS}}"] = str(int(input_addr))
        df.at[idx, "{{OUTPUT ADDRESS}}"] = str(int(output_addr))
        addr_xml = replace_many(
            tpl.addr_inout,
            {
                "{{INPUT ADDRESS}}": df.at[idx, "{{INPUT ADDRESS}}"],
                "{{INPUT ADDRESS LENGTH}}": str(int(in_len)),
                "{{OUTPUT ADDRESS}}": df.at[idx, "{{OUTPUT ADDRESS}}"],
                "{{OUTPUT ADDRESS LENGTH}}": str(int(out_len)),
            },
        )
        input_addr += even_byte_span(int(in_len))
        output_addr += even_byte_span(int(out_len))

    elif not pd.isna(in_len):
        assert input_addr is not None
        df.at[idx, "{{INPUT ADDRESS}}"] = str(int(input_addr))
        addr_xml = replace_many(
            tpl.addr_in,
            {
                "{{INPUT ADDRESS}}": df.at[idx, "{{INPUT ADDRESS}}"],
                "{{INPUT ADDRESS LENGTH}}": str(int(in_len)),
            },
        )
        input_addr += even_byte_span(int(in_len))

    elif not pd.isna(out_len):
        assert output_addr is not None
        df.at[idx, "{{OUTPUT ADDRESS}}"] = str(int(output_addr))
        addr_xml = replace_many(
            tpl.addr_out,
            {
                "{{OUTPUT ADDRESS}}": df.at[idx, "{{OUTPUT ADDRESS}}"],
                "{{OUTPUT ADDRESS LENGTH}}": str(int(out_len)),
            },
        )
        output_addr += even_byte_span(int(out_len))

    return addr_xml, input_addr, output_addr


def make_plc_tags_for_row(
    tpl: Templates, df: pd.DataFrame, idx, group_index: int, group_first_idx: Optional[int] = None, in_tags: str = "", out_tags: str = ""
):
    """Mutates df in-place via df.at; returns (in_tags, out_tags)."""
    # Optional column
    has_comment = "plc tag comment" in df.columns

    # INPUT
    if not pd.isna(df.at[idx, "{{INPUT ADDRESS LENGTH}}"]):
        start_addr = (df.at[group_first_idx, "{{INPUT ADDRESS}}"]
                      if group_first_idx is not None
                      else df.at[idx, "{{INPUT ADDRESS}}"])

        addr = next_plc_tag_address(group_index, df.at[idx, "{{INPUT PLC TAG DATA TYPE}}"], start_addr)
        df.at[idx, "{{INPUT PLC TAG ADDRESS}}"] = format_address(str(df.at[idx, "{{INPUT PLC TAG DATA TYPE}}"]), addr)
        df.at[idx, "{{INPUT PLC TAG NAME}}"] = f"{df.at[idx, 'full device tag']}{channel_suffix(df.at[idx, 'channel'])}_IN"

        in_tags += replace_many(
            tpl.tag_in,
            {
                "{{INPUT PLC TAG ADDRESS}}": str(df.at[idx, "{{INPUT PLC TAG ADDRESS}}"]),
                "{{INPUT PLC TAG NAME}}": str(df.at[idx, "{{INPUT PLC TAG NAME}}"]),
                "{{INPUT PLC TAG DATA TYPE}}": str(df.at[idx, "{{INPUT PLC TAG DATA TYPE}}"]),
                "{{PLC TAG COMMENT}}": saxutils.escape(str(df.at[idx, "plc tag comment"]) if has_comment else ""),
            },
        )

    # OUTPUT
    if not pd.isna(df.at[idx, "{{OUTPUT ADDRESS LENGTH}}"]):
        start_addr = (df.at[group_first_idx, "{{OUTPUT ADDRESS}}"]
                      if group_first_idx is not None
                      else df.at[idx, "{{OUTPUT ADDRESS}}"])

        addr = next_plc_tag_address(group_index, df.at[idx, "{{OUTPUT PLC TAG DATA TYPE}}"], start_addr)
        df.at[idx, "{{OUTPUT PLC TAG ADDRESS}}"] = format_address(str(df.at[idx, "{{OUTPUT PLC TAG DATA TYPE}}"]), addr)
        df.at[idx, "{{OUTPUT PLC TAG NAME}}"] = f"{df.at[idx, 'full device tag']}{channel_suffix(df.at[idx, 'channel'])}_OUT"

        out_tags += replace_many(
            tpl.tag_out,
            {
                "{{OUTPUT PLC TAG ADDRESS}}": str(df.at[idx, "{{OUTPUT PLC TAG ADDRESS}}"]),
                "{{OUTPUT PLC TAG NAME}}": str(df.at[idx, "{{OUTPUT PLC TAG NAME}}"]),
                "{{OUTPUT PLC TAG DATA TYPE}}": str(df.at[idx, "{{OUTPUT PLC TAG DATA TYPE}}"]),
                "{{PLC TAG COMMENT}}": saxutils.escape(str(df.at[idx, "plc tag comment"]) if has_comment else ""),
            },
        )

    return in_tags, out_tags


# -----------------------------
# Main
# -----------------------------

def main() -> None:
    check_required_files()

    eplan_df = pd.read_excel(BASE / "eplan_export_2.xlsx")
    hardware_map_df = pd.read_excel(BASE / "hardware_map.xlsx")

    hm_no_part = hardware_map_df.drop(columns="part number")
    type_match_df = eplan_df.merge(
        hm_no_part.dropna(subset=["eplan type identifier"]),
        on="eplan type identifier",
        how="left",
        indicator=True,
    )
    matched_by_type = type_match_df[type_match_df["_merge"] == "both"]

    unmatched_from_export = eplan_df.loc[type_match_df[type_match_df["_merge"] == "left_only"].index]
    part_match_df = unmatched_from_export.merge(
        hardware_map_df.drop(columns=["eplan type identifier"]),
        on="part number",
        how="left",
        indicator=True,
    ).set_index(unmatched_from_export.index)

    result = pd.concat([part_match_df, matched_by_type]).sort_index()
    result["part number missing"] = result["_merge"] != "both"
    result["requires manual configuration"] = ~result["eplan type identifier"].isin(hardware_map_df["eplan type identifier"])
    result = result.drop(columns="_merge")
    result["{{INPUT ADDRESS LENGTH}}"] = result["{{INPUT ADDRESS LENGTH}}"].astype("Int64")
    result["{{OUTPUT ADDRESS LENGTH}}"] = result["{{OUTPUT ADDRESS LENGTH}}"].astype("Int64")

    tpl = Templates.load(BASE)

    project_devices = ""
    project_subnets = ""
    project_links = ""

    link_number = 1
    subnet_number = 1

    cpu_rows = result[result["cpu name"].isna()].sort_index()

    for cpu_idx, cpu_row in cpu_rows.iterrows():
        plc_tag_tables = ""

        result.at[cpu_idx, "{{SUBNET NUMBER}}"] = subnet_number
        subnet_number += 1
        result.at[cpu_idx, "{{SUBNET UUID}}"] = new_uuid()

        result.at[cpu_idx, "{{NODE LINK NUMBER}}"] = link_number; link_number += 1
        result.at[cpu_idx, "{{NODE UUID}}"] = new_uuid()

        result.at[cpu_idx, "{{INTERFACE LINK NUMBER}}"] = link_number; link_number += 1
        result.at[cpu_idx, "{{IO SYSTEM UUID}}"] = new_uuid()

        cpu_template = Path(str(result.at[cpu_idx, "template"])).read_text(encoding="utf-8")
        cpu_xml = replace_many(
            cpu_template,
            {
                "{{DEVICE DT}}": str(result.at[cpu_idx, "full device tag"]),
                "{{STATION ID}}": str(result.at[cpu_idx, "station id"]),
                "{{NODE UUID}}": str(result.at[cpu_idx, "{{NODE UUID}}"]),
                "{{IO SYSTEM UUID}}": str(result.at[cpu_idx, "{{IO SYSTEM UUID}}"]),
                "{{TYPE IDENTIFIER}}": str(result.at[cpu_idx, "{{TYPE IDENTIFIER}}"]),
                "{{TYPE IDENTIFIER 1}}": str(result.at[cpu_idx, "{{TYPE IDENTIFIER 1}}"]),
            },
        )

        input_head = 0
        output_head = 0

        # CPU modules (modules share station id and cpu name equal to cpu's full device tag)
        if "<!-- @slot:MODULES-->" in cpu_xml:
            module_groups = result[(result["cpu name"] == cpu_row["full device tag"]) & (result["station id"] == cpu_row["full device tag"])].groupby("slot number")
            group_index = module_groups.cumcount()

            modules_xml = ""
            plc_in, plc_out = "", ""

            for _, module_group_df in module_groups:
                first_idx = module_group_df.index[0]

                addr_xml, input_head, output_head = make_address_block(tpl, result, first_idx, input_head, output_head)

                module_tpl_text = Path(str(result.at[first_idx, "template"])).read_text(encoding="utf-8")
                module_xml = replace_many(
                    module_tpl_text,
                    {
                        "{{DEVICE DT}}": str(result.at[first_idx, "full device tag"]),
                        "{{TYPE IDENTIFIER}}": str(result.at[first_idx, "{{TYPE IDENTIFIER}}"]),
                        "{{SLOT NUMBER}}": str(int(result.at[first_idx, "slot number"])),
                        "<!-- @slot:ADDRESS-->": addr_xml,
                    },
                )
                modules_xml += module_xml

                for row_idx, _ in module_group_df.iterrows():
                    plc_in, plc_out = make_plc_tags_for_row(
                        tpl=tpl,
                        df=result,
                        idx=row_idx,
                        group_index=int(group_index.loc[row_idx]),
                        group_first_idx=first_idx,
                        in_tags=plc_in,
                        out_tags=plc_out,
                    )

            cpu_xml = cpu_xml.replace("<!-- @slot:MODULES-->", modules_xml)
            plc_table_xml = replace_many(
                tpl.plc_tag_table,
                {"{{STATION ID}}": str(result.at[cpu_idx, "station id"]), "<!-- @slot:PLC_TAGS-->": plc_in + plc_out},
            )
            plc_tag_tables += plc_table_xml

        # Stations attached to CPU (different station id)
        stations = result[(result["cpu name"] == cpu_row["full device tag"]) & (result["station id"] != cpu_row["full device tag"])].groupby("station id")

        for _, station_group_df in stations:
            first_idx = station_group_df.index[0]

            result.at[first_idx, "{{NODE LINK NUMBER}}"] = link_number; link_number += 1
            result.at[first_idx, "{{NODE UUID}}"] = new_uuid()
            result.at[first_idx, "{{SUBNET UUID}}"] = str(result.at[cpu_idx, "{{SUBNET UUID}}"])

            result.at[first_idx, "{{INTERFACE LINK NUMBER}}"] = link_number; link_number += 1
            result.at[first_idx, "{{INTERFACE UUID}}"] = new_uuid()
            result.at[first_idx, "{{IO SYSTEM UUID}}"] = str(result.at[cpu_idx, "{{IO SYSTEM UUID}}"])

            station_tpl_text = Path(str(result.at[first_idx, "template"])).read_text(encoding="utf-8")
            station_xml = replace_many(
                station_tpl_text,
                {
                    "{{DEVICE DT}}": str(result.at[first_idx, "full device tag"]),
                    "{{STATION ID}}": str(result.at[first_idx, "station id"]),
                    "{{INTERFACE UUID}}": str(result.at[first_idx, "{{INTERFACE UUID}}"]),
                    "{{NODE UUID}}": str(result.at[first_idx, "{{NODE UUID}}"]),
                    "{{TYPE IDENTIFIER}}": str(result.at[first_idx, "{{TYPE IDENTIFIER}}"]),
                },
            )

            addr_xml, input_head, output_head = make_address_block(tpl, result, first_idx, input_head, output_head)
            if addr_xml:
                station_xml = station_xml.replace("<!-- @slot:ADDRESS-->", addr_xml)

            plc_in, plc_out = "", ""
            plc_in, plc_out = make_plc_tags_for_row(tpl, result, first_idx, group_index=0, group_first_idx=None, in_tags=plc_in, out_tags=plc_out)

            if not pd.isna(result.at[first_idx, "{{TYPE IDENTIFIER 1}}"]):
                station_xml = station_xml.replace("{{TYPE IDENTIFIER 1}}", str(result.at[first_idx, "{{TYPE IDENTIFIER 1}}"]))

            if "<!-- @slot:MODULES-->" in station_xml:
                module_groups = station_group_df.iloc[1:].groupby("slot number")
                group_index = module_groups.cumcount()

                modules_xml = ""

                for _, module_group_df in module_groups:
                    first_m_idx = module_group_df.index[0]

                    m_addr_xml, input_head, output_head = make_address_block(tpl, result, first_m_idx, input_head, output_head)

                    module_tpl_text = Path(str(result.at[first_m_idx, "template"])).read_text(encoding="utf-8")
                    module_xml = replace_many(
                        module_tpl_text,
                        {
                            "{{DEVICE DT}}": str(result.at[first_m_idx, "full device tag"]),
                            "{{TYPE IDENTIFIER}}": str(result.at[first_m_idx, "{{TYPE IDENTIFIER}}"]),
                            "{{SLOT NUMBER}}": str(int(result.at[first_m_idx, "slot number"])),
                            "<!-- @slot:ADDRESS-->": m_addr_xml,
                        },
                    )
                    modules_xml += module_xml

                    for row_idx, _ in module_group_df.iterrows():
                        plc_in, plc_out = make_plc_tags_for_row(
                            tpl=tpl,
                            df=result,
                            idx=row_idx,
                            group_index=int(group_index.loc[row_idx]),
                            group_first_idx=first_m_idx,
                            in_tags=plc_in,
                            out_tags=plc_out,
                        )

                station_xml = station_xml.replace("<!-- @slot:MODULES-->", modules_xml)

            else:
                for row_idx, _ in station_group_df.iloc[1:].iterrows():
                    addr_xml, input_head, output_head = make_address_block(tpl, result, row_idx, input_head, output_head)
                    if addr_xml:
                        station_xml = station_xml.replace("<!-- @slot:ADDRESS-->", addr_xml, 1)

                    if not pd.isna(result.at[row_idx, "{{TYPE IDENTIFIER 1}}"]):
                        station_xml = station_xml.replace("{{TYPE IDENTIFIER 1}}", str(result.at[row_idx, "{{TYPE IDENTIFIER 1}}"]), 1)

                    plc_in, plc_out = make_plc_tags_for_row(
                        tpl=tpl, df=result, idx=row_idx, group_index=0, group_first_idx=None, in_tags=plc_in, out_tags=plc_out
                    )

            plc_table_xml = replace_many(
                tpl.plc_tag_table,
                {"{{STATION ID}}": str(result.at[first_idx, "station id"]), "<!-- @slot:PLC_TAGS-->": plc_in + plc_out},
            )
            plc_tag_tables += plc_table_xml

            project_devices = station_xml + project_devices

            link_iface = replace_many(
                tpl.link_iface_iosys,
                {
                    "{{INTERFACE LINK NUMBER}}": str(result.at[first_idx, "{{INTERFACE LINK NUMBER}}"]),
                    "{{INTERFACE UUID}}": str(result.at[first_idx, "{{INTERFACE UUID}}"]),
                    "{{IO SYSTEM UUID}}": str(result.at[first_idx, "{{IO SYSTEM UUID}}"]),
                },
            )
            link_node = replace_many(
                tpl.link_node_subnet,
                {
                    "{{NODE LINK NUMBER}}": str(result.at[first_idx, "{{NODE LINK NUMBER}}"]),
                    "{{NODE UUID}}": str(result.at[first_idx, "{{NODE UUID}}"]),
                    "{{SUBNET UUID}}": str(result.at[first_idx, "{{SUBNET UUID}}"]),
                },
            )
            project_links = link_node + link_iface + project_links

        subnet_xml = replace_many(
            tpl.project_subnet,
            {
                "{{SUBNET UUID}}": str(result.at[cpu_idx, "{{SUBNET UUID}}"]),
                "{{SUBNET NUMBER}}": str(subnet_number),
            },
        )
        project_subnets += subnet_xml

        cpu_xml = cpu_xml.replace("<!-- @slot:PLC_TAG_TABLES-->", plc_tag_tables)
        project_devices = cpu_xml + project_devices

        link_node_cpu = replace_many(
            tpl.link_node_subnet,
            {
                "{{NODE LINK NUMBER}}": str(result.at[cpu_idx, "{{NODE LINK NUMBER}}"]),
                "{{NODE UUID}}": str(result.at[cpu_idx, "{{NODE UUID}}"]),
                "{{SUBNET UUID}}": str(result.at[cpu_idx, "{{SUBNET UUID}}"]),
            },
        )
        project_links += link_node_cpu

    project_text = tpl.project
    project_text = project_text.replace("<!-- @slot:SUBNETS-->", project_subnets)
    project_text = project_text.replace("<!-- @slot:DEVICES-->", project_devices)
    project_text = project_text.replace("<!-- @slot:LINKS-->", project_links)

    while "{{NEW UUID}}" in project_text:
        project_text = project_text.replace("{{NEW UUID}}", new_uuid(), 1)

    result.to_csv(OUTPUT_TABLE, index=False)

    dom = xml.dom.minidom.parseString(project_text)
    pretty_xml = dom.toprettyxml(indent="  ")
    cleaned_xml = re.sub(r"^\s*$\n", "", pretty_xml, flags=re.MULTILINE).replace("\ufeff", "")
    OUTPUT_AML.write_text(cleaned_xml, encoding="utf-8")


if __name__ == "__main__":
    main()
