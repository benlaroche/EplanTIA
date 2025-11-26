"""
AML Generator
------------------------

How it flows:

1) Load Excel inputs (EPLAN export + hardware map) and the XML templates.
2) Create a merged "result_df" that maps devices (by eplan type or part number)
   to template metadata. Mark rows that require manual configuration.
3) For each CPU (rows where 'cpu name' is NaN):
   - Assign subnet + UUIDs.
   - Build the CPU device block and, if present, its module blocks.
   - Build all station blocks that hang from this CPU, including modules or
     subsequent module-less rows. Generate PLC tags and address fragments as you go.
   - Generate link blocks and subnet blocks.
4) Assemble the final project.xml with all subnets, devices, and links.
5) Replace {{NEW UUID}} placeholders with real UUIDs.
6) Save a CSV of the generated table and a pretty-printed .aml file.

"""

from __future__ import annotations

import math
import re
import uuid
from functools import lru_cache
from pathlib import Path
from typing import Dict, Tuple, Optional

import pandas as pd
import xml.dom.minidom
import xml.sax.saxutils as saxutils


# ==============================
# String Constants / Placeholders
# ==============================

# Table details: eplan export name and column names
EPLAN_EXPORT_XLSX = 'eplan_export_2.xlsx'
STATION_ID = '{{STATION ID}}'
FULL_DEVICE_TAG = '{{FULL DEVICE TAG}}'
CPU_NAME = 'cpu name'
SLOT_NUMBER = '{{SLOT NUMBER}}'
CHANNEL = 'channel'
PLC_TAG_COMMENT = '{{PLC TAG COMMENT}}'

# Keys between export and map
EPLAN_TYPE_IDENTIFIER = 'eplan type identifier'
PART_NUMBER = 'part number'

# Hardware map file + columns
HARDWARE_MAP_XLSX = 'hardware_map.xlsx'
TEMPLATE = 'template'
TYPE_IDENTIFIER = '{{TYPE IDENTIFIER}}'
TYPE_IDENTIFIER_1 = '{{TYPE IDENTIFIER 1}}'
INPUT_ADDRESS_LENGTH = '{{INPUT ADDRESS LENGTH}}'
INPUT_PLC_TAG_DATA_TYPE = '{{INPUT PLC TAG DATA TYPE}}'
OUTPUT_ADDRESS_LENGTH = '{{OUTPUT ADDRESS LENGTH}}'
OUTPUT_PLC_TAG_DATA_TYPE = '{{OUTPUT PLC TAG DATA TYPE}}'

# Columns added during generation
SUBNET_NUMBER = '{{SUBNET NUMBER}}'
SUBNET_UUID = '{{SUBNET UUID}}'
NODE_LINK_NUMBER = '{{NODE LINK NUMBER}}'
NODE_UUID = '{{NODE UUID}}'
INTERFACE_LINK_NUMBER = '{{INTERFACE LINK NUMBER}}'
INTERFACE_UUID = '{{INTERFACE UUID}}'
IO_SYSTEM_UUID = '{{IO SYSTEM UUID}}'
INPUT_ADDRESS = '{{INPUT ADDRESS}}'
OUTPUT_ADDRESS = '{{OUTPUT ADDRESS}}'
INPUT_PLC_TAG_ADDRESS = '{{INPUT PLC TAG ADDRESS}}'
INPUT_PLC_TAG_NAME = '{{INPUT PLC TAG NAME}}'
OUTPUT_PLC_TAG_ADDRESS = '{{OUTPUT PLC TAG ADDRESS}}'
OUTPUT_PLC_TAG_NAME = '{{OUTPUT PLC TAG NAME}}'

# Templates (non-export specific)
commonTemplatePath = Path('commonTemplates/')
project_template = (commonTemplatePath / "project.xml").read_text(encoding='utf-8')
project_subnet_template = (commonTemplatePath / "project_subnet.xml").read_text(encoding='utf-8')
project_link_interfaceToIoSystem_template = (commonTemplatePath / "project_link_interfaceToIoSystem.xml").read_text(encoding='utf-8')
project_link_nodeToSubnet_template = (commonTemplatePath / "project_link_nodeToSubnet.xml").read_text(encoding='utf-8')
address_inputOutput_template = (commonTemplatePath / "address_inputOutput.xml").read_text(encoding='utf-8')
address_input_template = (commonTemplatePath / "address_input.xml").read_text(encoding='utf-8')
address_output_template = (commonTemplatePath / "address_output.xml").read_text(encoding='utf-8')
plc_tag_table_template = (commonTemplatePath / "plc_tag_table.xml").read_text(encoding='utf-8')
plcTag_input_template = (commonTemplatePath / "plcTag_input.xml").read_text(encoding='utf-8')
plcTag_output_template = (commonTemplatePath / "plcTag_output.xml").read_text(encoding='utf-8')
userTemplatePath = Path('userTemplates/')
NEW_UUID = "{{NEW UUID}}"

# Template slots
TEMPLATE_SLOT_MODULES = '<!-- @slot:MODULES-->'
TEMPLATE_SLOT_ADDRESS = '<!-- @slot:ADDRESS-->'
TEMPLATE_SLOT_PLC_TAGS = '<!-- @slot:PLC_TAGS-->'
TEMPLATE_SLOT_PLC_TAG_TABLES = '<!-- @slot:PLC_TAG_TABLES-->'
TEMPLATE_SLOT_SUBNETS = '<!-- @slot:SUBNETS-->'
TEMPLATE_SLOT_DEVICES = '<!-- @slot:DEVICES-->'
TEMPLATE_SLOT_LINKS = '<!-- @slot:LINKS-->'


# Outputs
OUTPUT_DIR = Path('output')
GENERATED_TABLE = OUTPUT_DIR / 'generated_table.csv'
GENERATED_PROJECT = OUTPUT_DIR / 'generated_project.aml'


# ===============
# Helper utilities
# ===============

def ensure_output_dir() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


@lru_cache(maxsize=None)
def read_template(relative_to_user_templates: str) -> str:
    """Cached loader for user templates."""
    path = userTemplatePath / relative_to_user_templates
    if not path.exists():
        raise FileNotFoundError(f"Template not found: {path}")
    return path.read_text(encoding='utf-8')


def fill(template: str, replacements: Dict[str, object]) -> str:
    """Simple placeholder replacer; converts values to strings and tolerates None."""
    s = template
    for placeholder, value in replacements.items():
        s = s.replace(placeholder, "" if value is None else str(value))
    return s


def even_bytes_from_bits(bit_length: float | int) -> int:
    """Compute byte size rounded up to even byte boundary."""
    result_ceil = math.ceil(float(bit_length) / 8.0)
    return result_ceil if result_ceil % 2 == 0 else result_ceil + 1


def format_address(datatype: str, plc_tag_address) -> str:
    """Format PLC address with type prefixes as in original script."""
    prefix_decimal_map = {
        'Byte': 'B', 'SInt': 'B', 'USInt': 'B',
        'Word': 'W', 'Int': 'W', 'UInt': 'W',
        'DWord': 'D', 'DInt': 'D', 'UDInt': 'D', 'Real': 'D',
    }
    prefix = prefix_decimal_map.get(datatype)
    if prefix is None:
        return str(float(plc_tag_address))
    return f"{prefix}{int(plc_tag_address)}"


def get_next_plctag_address(channel, datatype: str, start_address):
    """
    Compute the next PLC tag address in the group.
    Note: Keeps original Bool and non-bool behavior (including the >=8 case).
    """
    prefix_group_map = {
        8: ['Byte', 'SInt', 'USInt'],
        16: ['Word', 'Int', 'UInt'],
        32: ['DWord', 'DInt', 'UDInt', 'Real'],
        64: ['LWord', 'LInt', 'ULInt', 'LReal']
    }

    if datatype == 'Bool':
        if int(channel) < 8:
            return float(f"{int(start_address)}.{int(channel)}")
        else:
            return float(f"{int(start_address) + 1}.{int(channel)}")

    byte_width: Optional[int] = None
    for length_bits, types in prefix_group_map.items():
        if datatype in types:
            byte_width = length_bits // 8
            break

    if byte_width is not None:
        return int(int(start_address) + int(channel) * byte_width)
    return start_address


def channel_suffix(channel) -> str:
    """Format _<channel> or empty string."""
    if pd.isna(channel):
        return ""
    try:
        return f"_{int(channel)}"
    except (ValueError, TypeError):
        return ""


def xml_escape(text: object) -> str:
    return saxutils.escape(str(text))


# ==================
# Data prep (merge)
# ==================

def build_result_df() -> pd.DataFrame:
    eplan_df = pd.read_excel(EPLAN_EXPORT_XLSX)
    hardware_map_df = pd.read_excel(HARDWARE_MAP_XLSX)

    # Match by type identifier first
    hardware_map_df_dropparts = hardware_map_df.drop(columns=PART_NUMBER)
    type_match_df = eplan_df.merge(
        hardware_map_df_dropparts.dropna(subset=[EPLAN_TYPE_IDENTIFIER]),
        on=EPLAN_TYPE_IDENTIFIER,
        how='left',
        indicator=True
    )
    matched_by_type = type_match_df[type_match_df['_merge'] == 'both']

    # For unmatched rows, try part number
    unmatched_from_export = eplan_df.loc[type_match_df[type_match_df['_merge'] == 'left_only'].index]
    part_match_df = unmatched_from_export.merge(
        hardware_map_df.drop(columns=[EPLAN_TYPE_IDENTIFIER]),
        on=PART_NUMBER,
        how='left',
        indicator=True
    ).set_index(unmatched_from_export.index)

    # Combine respecting original order
    result = pd.concat([part_match_df, matched_by_type]).sort_index()

    # Flags
    result['part number missing'] = result['_merge'] != "both"
    result['requires manual configuration'] = ~result[EPLAN_TYPE_IDENTIFIER].isin(hardware_map_df[EPLAN_TYPE_IDENTIFIER])
    result = result.drop(columns='_merge')

    # Normalize to nullable Int for addressing lengths
    result[INPUT_ADDRESS_LENGTH] = result[INPUT_ADDRESS_LENGTH].astype('Int64')
    result[OUTPUT_ADDRESS_LENGTH] = result[OUTPUT_ADDRESS_LENGTH].astype('Int64')

    return result


# ==========================================
# Address and PLC tag fragment construction
# ==========================================

def assign_addresses_and_fragment(
    df: pd.DataFrame,
    row_idx,
    input_start: int,
    output_start: int
) -> Tuple[str, int, int]:
    """
    For df[row_idx], assign INPUT/OUTPUT_ADDRESS (if lengths exist) and return the
    corresponding XML address fragment. Also updates and returns the running
    input/output address counters.
    """
    addr_frag = ""
    in_len = df.at[row_idx, INPUT_ADDRESS_LENGTH]
    out_len = df.at[row_idx, OUTPUT_ADDRESS_LENGTH]

    if not pd.isna(in_len) and not pd.isna(out_len):
        df.at[row_idx, INPUT_ADDRESS] = str(int(input_start))
        df.at[row_idx, OUTPUT_ADDRESS] = str(int(output_start))
        addr_frag = fill(address_inputOutput_template, {
            INPUT_ADDRESS: df.at[row_idx, INPUT_ADDRESS],
            INPUT_ADDRESS_LENGTH: str(in_len),
            OUTPUT_ADDRESS: df.at[row_idx, OUTPUT_ADDRESS],
            OUTPUT_ADDRESS_LENGTH: str(out_len)
        })
        input_start += even_bytes_from_bits(int(in_len))
        output_start += even_bytes_from_bits(int(out_len))

    elif not pd.isna(in_len):
        df.at[row_idx, INPUT_ADDRESS] = str(int(input_start))
        addr_frag = fill(address_input_template, {
            INPUT_ADDRESS: df.at[row_idx, INPUT_ADDRESS],
            INPUT_ADDRESS_LENGTH: str(in_len)
        })
        input_start += even_bytes_from_bits(int(in_len))

    elif not pd.isna(out_len):
        df.at[row_idx, OUTPUT_ADDRESS] = str(int(output_start))
        addr_frag = fill(address_output_template, {
            OUTPUT_ADDRESS: df.at[row_idx, OUTPUT_ADDRESS],
            OUTPUT_ADDRESS_LENGTH: str(out_len)
        })
        output_start += even_bytes_from_bits(int(out_len))

    return addr_frag, input_start, output_start


def make_plc_tag_fragments_for_row(
    df: pd.DataFrame,
    row_idx,
    # For module groups (where each channel is an additional row)
    group_index: Optional[int] = None,
    base_row_idx_for_group: Optional[int] = None
) -> Tuple[str, str]:
    """
    Produce input/output PLC tag XML fragments for df[row_idx] and update tag
    address/name columns in-place. For grouped modules, pass the `group_index`
    and the base row index for the slot so addressing uses the slot start address.
    """
    in_xml = ""
    out_xml = ""

    # Input PLC tag
    if not pd.isna(df.at[row_idx, INPUT_ADDRESS_LENGTH]):
        if base_row_idx_for_group is not None and group_index is not None:
            start = df.at[base_row_idx_for_group, INPUT_ADDRESS]
            next_addr = get_next_plctag_address(group_index, df.at[row_idx, INPUT_PLC_TAG_DATA_TYPE], start)
        else:
            next_addr = df.at[row_idx, INPUT_ADDRESS]

        df.at[row_idx, INPUT_PLC_TAG_ADDRESS] = format_address(df.at[row_idx, INPUT_PLC_TAG_DATA_TYPE], next_addr)
        df.at[row_idx, INPUT_PLC_TAG_NAME] = f"{df.at[row_idx, FULL_DEVICE_TAG]}{channel_suffix(df.at[row_idx, CHANNEL])}_IN"

        in_xml = fill(plcTag_input_template, {
            INPUT_PLC_TAG_ADDRESS: df.at[row_idx, INPUT_PLC_TAG_ADDRESS],
            INPUT_PLC_TAG_NAME: df.at[row_idx, INPUT_PLC_TAG_NAME],
            INPUT_PLC_TAG_DATA_TYPE: str(df.at[row_idx, INPUT_PLC_TAG_DATA_TYPE]),
            PLC_TAG_COMMENT: xml_escape(df.at[row_idx, PLC_TAG_COMMENT])
        })

    # Output PLC tag
    if not pd.isna(df.at[row_idx, OUTPUT_ADDRESS_LENGTH]):
        if base_row_idx_for_group is not None and group_index is not None:
            start = df.at[base_row_idx_for_group, OUTPUT_ADDRESS]
            next_addr = get_next_plctag_address(group_index, df.at[row_idx, OUTPUT_PLC_TAG_DATA_TYPE], start)
        else:
            next_addr = df.at[row_idx, OUTPUT_ADDRESS]

        df.at[row_idx, OUTPUT_PLC_TAG_ADDRESS] = format_address(df.at[row_idx, OUTPUT_PLC_TAG_DATA_TYPE], next_addr)
        df.at[row_idx, OUTPUT_PLC_TAG_NAME] = f"{df.at[row_idx, FULL_DEVICE_TAG]}{channel_suffix(df.at[row_idx, CHANNEL])}_OUT"

        out_xml = fill(plcTag_output_template, {
            OUTPUT_PLC_TAG_ADDRESS: df.at[row_idx, OUTPUT_PLC_TAG_ADDRESS],
            OUTPUT_PLC_TAG_NAME: df.at[row_idx, OUTPUT_PLC_TAG_NAME],
            OUTPUT_PLC_TAG_DATA_TYPE: str(df.at[row_idx, OUTPUT_PLC_TAG_DATA_TYPE]),
            PLC_TAG_COMMENT: xml_escape(df.at[row_idx, PLC_TAG_COMMENT])
        })

    return in_xml, out_xml


def build_modules_for_grouped_rows(
    df: pd.DataFrame,
    grouped: pd.core.groupby.generic.DataFrameGroupBy,
    input_start: int,
    output_start: int
) -> Tuple[str, str, str, int, int]:
    """
    Build <MODULES> fragment for a grouped set of rows (by SLOT_NUMBER).
    Returns: modules_xml, plc_inputs_xml, plc_outputs_xml, new_input_start, new_output_start
    """
    modules_xml = ""
    plc_in_acc = ""
    plc_out_acc = ""

    for _, group_df in grouped:
        # cumcount() gives channel index per row within this slot
        group_index_series = group_df.cumcount()
        first_idx = group_df.index[0]

        # Assign addresses for the first row (slot start) and build its address fragment
        addr_frag, input_start, output_start = assign_addresses_and_fragment(df, first_idx, input_start, output_start)

        # Build the module from its template using the address fragment
        module_template = read_template(df.at[first_idx, TEMPLATE])
        module_xml = fill(module_template, {
            FULL_DEVICE_TAG: df.at[first_idx, FULL_DEVICE_TAG],
            TYPE_IDENTIFIER: df.at[first_idx, TYPE_IDENTIFIER],
            SLOT_NUMBER: str(int(df.at[first_idx, SLOT_NUMBER])),
            TEMPLATE_SLOT_ADDRESS: addr_frag
        })
        modules_xml += module_xml

        # Now build PLC tags for each row in the group
        for row_idx in group_df.index:
            gi = int(group_index_series.loc[row_idx])
            in_xml, out_xml = make_plc_tag_fragments_for_row(
                df, row_idx,
                group_index=gi,
                base_row_idx_for_group=first_idx
            )
            plc_in_acc += in_xml
            plc_out_acc += out_xml

    return modules_xml, plc_in_acc, plc_out_acc, input_start, output_start


# ==========================
# XML Assembly per CPU tree
# ==========================

def build_cpu_tree(df: pd.DataFrame, cpu_idx, link_counter_start: int, subnet_counter_start: int) -> Tuple[str, str, str, int, int]:
    """
    Build devices/subnets/links XML for a single CPU and its stations/modules.
    Returns: devices_xml, subnets_xml, links_xml, next_link_number, next_subnet_number
    """
    devices_xml = ""
    subnets_xml = ""
    links_xml = ""

    link_number = link_counter_start
    subnet_number = subnet_counter_start

    # Assign network/subnet + UUIDs for the CPU
    assigned_subnet_number = subnet_number
    df.at[cpu_idx, SUBNET_NUMBER] = assigned_subnet_number
    subnet_number += 1

    df.at[cpu_idx, SUBNET_UUID] = str(uuid.uuid4())
    df.at[cpu_idx, NODE_LINK_NUMBER] = link_number; link_number += 1
    df.at[cpu_idx, NODE_UUID] = str(uuid.uuid4())
    df.at[cpu_idx, INTERFACE_LINK_NUMBER] = link_number; link_number += 1
    df.at[cpu_idx, IO_SYSTEM_UUID] = str(uuid.uuid4())

    # Build CPU base
    cpu_template = read_template(df.at[cpu_idx, TEMPLATE])
    cpu_xml = fill(cpu_template, {
        FULL_DEVICE_TAG: df.at[cpu_idx, FULL_DEVICE_TAG],
        STATION_ID: df.at[cpu_idx, STATION_ID],
        NODE_UUID: df.at[cpu_idx, NODE_UUID],
        IO_SYSTEM_UUID: df.at[cpu_idx, IO_SYSTEM_UUID],
        TYPE_IDENTIFIER: df.at[cpu_idx, TYPE_IDENTIFIER],
        TYPE_IDENTIFIER_1: str(df.at[cpu_idx, TYPE_IDENTIFIER_1])
    })

    # CPU memory allocation base
    input_start = 0
    output_start = 0

    plc_tag_tables_acc = ""

    # If CPU has module slot, build its modules (modules that belong to CPU=station==cpu tag)
    if TEMPLATE_SLOT_MODULES in cpu_xml:
        module_rows = df[(df[CPU_NAME] == df.at[cpu_idx, FULL_DEVICE_TAG]) & (df[STATION_ID] == df.at[cpu_idx, FULL_DEVICE_TAG])]
        if not module_rows.empty:
            grouped = module_rows.groupby(SLOT_NUMBER)
            modules_xml, plc_in, plc_out, input_start, output_start = build_modules_for_grouped_rows(
                df, grouped, input_start, output_start
            )
            cpu_xml = cpu_xml.replace(TEMPLATE_SLOT_MODULES, modules_xml)

            # PLC tag table for the CPU itself
            tag_table_xml = fill(plc_tag_table_template, {
                STATION_ID: df.at[cpu_idx, STATION_ID],
                TEMPLATE_SLOT_PLC_TAGS: plc_in + plc_out
            })
            plc_tag_tables_acc += tag_table_xml

    # Stations that belong to this CPU but are not the CPU itself
    station_groups = df[(df[CPU_NAME] == df.at[cpu_idx, FULL_DEVICE_TAG]) & (df[STATION_ID] != df.at[cpu_idx, FULL_DEVICE_TAG])].groupby(STATION_ID)

    for _, station_df in station_groups:
        first_idx = station_df.index[0]
        first_row = station_df.loc[first_idx]

        # Assign links/UUIDs for the station head and inherit CPU IO/SUBNET references
        df.at[first_idx, NODE_LINK_NUMBER] = link_number; link_number += 1
        df.at[first_idx, NODE_UUID] = str(uuid.uuid4())
        df.at[first_idx, SUBNET_UUID] = df.at[cpu_idx, SUBNET_UUID]

        df.at[first_idx, INTERFACE_LINK_NUMBER] = link_number; link_number += 1
        df.at[first_idx, INTERFACE_UUID] = str(uuid.uuid4())
        df.at[first_idx, IO_SYSTEM_UUID] = df.at[cpu_idx, IO_SYSTEM_UUID]

        # Build station head
        station_template = read_template(df.at[first_idx, TEMPLATE])
        station_xml = fill(station_template, {
            FULL_DEVICE_TAG: df.at[first_idx, FULL_DEVICE_TAG],
            STATION_ID: df.at[first_idx, STATION_ID],
            INTERFACE_UUID: df.at[first_idx, INTERFACE_UUID],
            NODE_UUID: df.at[first_idx, NODE_UUID],
            TYPE_IDENTIFIER: df.at[first_idx, TYPE_IDENTIFIER]
        })

        # Address + PLC tags for the head row
        addr_frag, input_start, output_start = assign_addresses_and_fragment(df, first_idx, input_start, output_start)
        if addr_frag:
            station_xml = station_xml.replace(TEMPLATE_SLOT_ADDRESS, addr_frag)

        plc_in_acc = ""
        plc_out_acc = ""
        in_xml, out_xml = make_plc_tag_fragments_for_row(df, first_idx)
        plc_in_acc += in_xml
        plc_out_acc += out_xml

        # Add TYPE_IDENTIFIER_1 if present
        if not pd.isna(first_row[TYPE_IDENTIFIER_1]):
            station_xml = station_xml.replace(TYPE_IDENTIFIER_1, str(df.at[first_idx, TYPE_IDENTIFIER_1]))

        # Does this station template accept modules?
        if TEMPLATE_SLOT_MODULES in station_xml:
            # Modules start at row 2+ in the group (skip the head row)
            station_modules_df = station_df.iloc[1:]
            if not station_modules_df.empty:
                grouped = station_modules_df.groupby(SLOT_NUMBER)
                modules_xml, mod_in, mod_out, input_start, output_start = build_modules_for_grouped_rows(
                    df, grouped, input_start, output_start
                )
                station_xml = station_xml.replace(TEMPLATE_SLOT_MODULES, modules_xml)
                plc_in_acc += mod_in
                plc_out_acc += mod_out
        else:
            # Subsequent non-module rows: each contributes address + PLC tags, and we
            # inject each address fragment in-order via a single replacement.
            for row_idx in station_df.index[1:]:
                addr_frag, input_start, output_start = assign_addresses_and_fragment(df, row_idx, input_start, output_start)
                if addr_frag:
                    station_xml = station_xml.replace(TEMPLATE_SLOT_ADDRESS, addr_frag, 1)

                in_xml, out_xml = make_plc_tag_fragments_for_row(df, row_idx)
                plc_in_acc += in_xml
                plc_out_acc += out_xml

                # TYPE_IDENTIFIER_1 may appear multiple times; replace once per row if present
                if not pd.isna(df.at[row_idx, TYPE_IDENTIFIER_1]):
                    station_xml = station_xml.replace(TYPE_IDENTIFIER_1, str(df.at[row_idx, TYPE_IDENTIFIER_1]), 1)

        # PLC tag table for this station
        tag_table_xml = fill(plc_tag_table_template, {
            STATION_ID: df.at[first_idx, STATION_ID],
            TEMPLATE_SLOT_PLC_TAGS: plc_in_acc + plc_out_acc
        })
        plc_tag_tables_acc += tag_table_xml

        # Accumulate this device
        devices_xml = station_xml + devices_xml  # maintain original ordering (prepend)

        # Links for this station
        link_interface_to_io = fill(project_link_interfaceToIoSystem_template, {
            INTERFACE_LINK_NUMBER: df.at[first_idx, INTERFACE_LINK_NUMBER],
            INTERFACE_UUID: df.at[first_idx, INTERFACE_UUID],
            IO_SYSTEM_UUID: df.at[first_idx, IO_SYSTEM_UUID]
        })
        link_node_to_subnet = fill(project_link_nodeToSubnet_template, {
            NODE_LINK_NUMBER: df.at[first_idx, NODE_LINK_NUMBER],
            NODE_UUID: df.at[first_idx, NODE_UUID],
            SUBNET_UUID: df.at[first_idx, SUBNET_UUID]
        })
        links_xml = link_node_to_subnet + link_interface_to_io + links_xml

    # Subnet for this CPU (use the assigned subnet number)
    subnet_xml = fill(project_subnet_template, {
        SUBNET_UUID: df.at[cpu_idx, SUBNET_UUID],
        SUBNET_NUMBER: str(assigned_subnet_number)
    })
    subnets_xml += subnet_xml

    # Insert PLC tag tables into CPU block and add CPU to devices
    cpu_xml = cpu_xml.replace(TEMPLATE_SLOT_PLC_TAG_TABLES, plc_tag_tables_acc)
    devices_xml = cpu_xml + devices_xml

    # Link CPU node to its subnet
    cpu_link_node_to_subnet = fill(project_link_nodeToSubnet_template, {
        NODE_LINK_NUMBER: df.at[cpu_idx, NODE_LINK_NUMBER],
        NODE_UUID: df.at[cpu_idx, NODE_UUID],
        SUBNET_UUID: df.at[cpu_idx, SUBNET_UUID]
    })
    links_xml = links_xml + cpu_link_node_to_subnet

    return devices_xml, subnets_xml, links_xml, link_number, subnet_number


# ======================
# Project XML Finalization
# ======================

def replace_new_uuids(xml_text: str) -> str:
    """Replace every occurrence of {{NEW UUID}} with a fresh UUID."""
    while NEW_UUID in xml_text:
        xml_text = xml_text.replace(NEW_UUID, str(uuid.uuid4()), 1)
    return xml_text


def prettify_xml(xml_text: str) -> str:
    dom = xml.dom.minidom.parseString(xml_text)
    pretty_xml = dom.toprettyxml(indent="  ")
    # Remove blank lines and BOM-like chars
    cleaned = re.sub(r'^\s*$\n', '', pretty_xml, flags=re.MULTILINE)
    return cleaned.replace('\ufeff', '')


# =====
# Main
# =====

def main() -> None:
    ensure_output_dir()

    # Prepare merged dataframe
    result_df = build_result_df()

    # Start a blank project aggregation
    project_devices = ""
    project_subnets = ""
    project_links = ""

    link_number = 1
    subnet_number = 1

    # Each CPU is a row with no CPU_NAME (same as original)
    cpu_rows = result_df[result_df[CPU_NAME].isna()]
    for cpu_idx, _ in cpu_rows.iterrows():
        devices_xml, subnets_xml, links_xml, link_number, subnet_number = build_cpu_tree(
            result_df, cpu_idx, link_number, subnet_number
        )
        project_devices += devices_xml
        project_subnets += subnets_xml
        project_links += links_xml

    # Insert slots into the project template
    project = fill(project_template, {
        TEMPLATE_SLOT_SUBNETS: project_subnets,
        TEMPLATE_SLOT_DEVICES: project_devices,
        TEMPLATE_SLOT_LINKS: project_links
    })

    # Replace any NEW_UUID placeholders and prettify
    project = replace_new_uuids(project)
    pretty = prettify_xml(project)

    # Save outputs
    result_df.to_csv(GENERATED_TABLE, index=False)
    GENERATED_PROJECT.write_text(pretty, encoding='utf-8')

    # Optional: print paths to outputs
    print(f"Wrote: {GENERATED_TABLE}")
    print(f"Wrote: {GENERATED_PROJECT}")


if __name__ == "__main__":
    main()
