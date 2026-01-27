# ------------------------------------------------------------------------------------------------------------------------------------
# region Description:
# This function takes eplan export data, a hardware map, and .xml templates as inputs
# The script produces a .aml file that can be imported into TIA portal. The way this is
# accomplished is mainly by replacing string placeholders in the xml templates from information
# mapped to the eplan export data. 
# A table is also created that tells you which modules require further manual configuration.
import numpy as np
import pandas as pd
import uuid
import xml.dom.minidom
import re
import xml.sax.saxutils
import tabulate
import math
# endregion

# ------------------------------------------------------------------------------------------------------------------------------------
# region String Constants
# anything inside {{}} corresponds to replacement text inside a template

# Table details: eplan export name and column names
EPLAN_EXPORT_XLSX = 'eplan_export_7.xlsx'

STATION_ID = '{{STATION ID}}'
FULL_DEVICE_TAG = '{{FULL DEVICE TAG}}'
CPU_NAME = 'cpu name'
SLOT_NUMBER = '{{SLOT NUMBER}}'
CHANNEL = 'channel'
FUNCTION_TEXT = '{{FUNCTION TEXT}}'
END_DEVICE_PART_NUMBER = 'end device part number'
CONVERTER_PART_NUMBER = 'converter part number'
END_DEVICE_FULL_DEVICE_TAG = 'end device full device tag'

# Table details: Column names that are keys between export and map
EPLAN_TYPE_IDENTIFIER = 'eplan type identifier'
PART_NUMBER = 'part number'

# Table details: hardware map name and column names
HARDWARE_MAP_XLSX = 'hardware_map.xlsx'
TEMPLATE = 'template'
TYPE_IDENTIFIER = '{{TYPE IDENTIFIER}}'
TYPE_IDENTIFIER_1 = '{{TYPE IDENTIFIER 1}}'
INPUT_ADDRESS_LENGTH = '{{INPUT ADDRESS LENGTH}}'
INPUT_PLC_TAG_DATA_TYPE = '{{INPUT PLC TAG DATA TYPE}}'
OUTPUT_ADDRESS_LENGTH = '{{OUTPUT ADDRESS LENGTH}}'
OUTPUT_PLC_TAG_DATA_TYPE = '{{OUTPUT PLC TAG DATA TYPE}}'

# Table details: column names that need to be added for aml file
PLC_TAG_COMMENT = '{{PLC TAG COMMENT}}'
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

# Table details: column names that need to be added for generating source code
SOFTWARE_MAP_XLSX = 'software_map.xlsx'
DATA_BLOCK_NAME = '{{DATA BLOCK NAME}}'
FUNCTION_BLOCK_TYPE = '{{FUNCTION BLOCK TYPE}}'
SOFTWARE_GENERATION_FAILED = 'software generation failed'
SOFTWARE_CONFIGURATION_REQUIRED = 'software configuration required'
PART_NUMBER_AND_CONVERTER = 'part number and converter'

# Table details: auditing
HARDWARE_CONFIGURATION_REQUIRED = 'hardware configuration required'
IO_CHECK_OUT = 'IO check out'

# Non export specific xml formated templates for aml
commonTemplatePath = 'commonTemplates/'
project_template = open(commonTemplatePath + "project.xml", 'r', encoding='utf-8').read()
project_subnet_template = open(commonTemplatePath + "project_subnet.xml", 'r', encoding='utf-8').read()
project_link_interfaceToIoSystem_template = open(commonTemplatePath + "project_link_interfaceToIoSystem.xml", 'r', encoding='utf-8').read()
project_link_nodeToSubnet_template = open(commonTemplatePath + "project_link_nodeToSubnet.xml", 'r', encoding='utf-8').read()
address_inputOutput_template = open(commonTemplatePath + "address_inputOutput.xml", 'r', encoding='utf-8').read()
address_input_template = open(commonTemplatePath + "address_input.xml", 'r', encoding='utf-8').read()
address_output_template = open(commonTemplatePath + "address_output.xml", 'r', encoding='utf-8').read()
plc_tag_table_template = open(commonTemplatePath + "plc_tag_table.xml", 'r', encoding='utf-8').read()
plcTag_input_template = open(commonTemplatePath + "plcTag_input.xml", 'r', encoding='utf-8').read()
plcTag_output_template = open(commonTemplatePath + "plcTag_output.xml", 'r', encoding='utf-8').read()
userTemplatePath = 'userTemplates/'
NEW_UUID = "{{NEW UUID}}"

# Non export specific xml slot names
TEMPLATE_SLOT_MODULES = '<!-- @slot:MODULES-->'
TEMPLATE_SLOT_ADDRESS = '<!-- @slot:ADDRESS-->'
TEMPLATE_SLOT_PLC_TAGS = '<!-- @slot:PLC_TAGS-->'
TEMPLATE_SLOT_PLC_TAG_TABLES = '<!-- @slot:PLC_TAG_TABLES-->'
TEMPLATE_SLOT_SUBNETS = '<!-- @slot:SUBNETS-->'
TEMPLATE_SLOT_DEVICES = '<!-- @slot:DEVICES-->'
TEMPLATE_SLOT_LINKS = '<!-- @slot:LINKS-->'

# Output file directory and names
output_path = 'output/'
GENERATED_TABLE = output_path + 'generated_table.csv'
GENERATED_IO_CHECK_OUT_TABLE = output_path + 'generated_IO_check_out_table.csv'
GENERATED_PROJECT = output_path + 'generated_project.aml'

# templates for source code
softwareTemplatePath = 'softwareTemplates/'
db_template = open(softwareTemplatePath + "db.txt", 'r', encoding='utf-8-sig').read()
ob_template = open(softwareTemplatePath + "ob.txt", 'r', encoding='utf-8-sig').read()
ob_idb_call_input_template = open(softwareTemplatePath + "ob_idb_call_input.txt", 'r', encoding='utf-8-sig').read()
ob_idb_call_input_output_template = open(softwareTemplatePath + "ob_idb_call_input_output.txt", 'r', encoding='utf-8-sig').read()
ob_idb_call_output_template = open(softwareTemplatePath + "ob_idb_call_output.txt", 'r', encoding='utf-8-sig').read()

# replacement text for source code
INSTANCE_DATA_BLOCK_CALLS = '{{INSTANCE DATA BLOCK CALLS}}'

# endregion

# ------------------------------------------------------------------------------------------------------------------------------------
# region Export Mapping
# Map rows of hardware map to the eplan export
# Furth columns will be appended later in the script
eplan_df = pd.read_excel(EPLAN_EXPORT_XLSX)
# print(tabulate.tabulate(eplan_df, headers="keys", tablefmt="psql"))
# add the {{PLC TAG COMMENT}} field by concatenating function text, end device part number/full device tag, and converter part number
eplan_df[PLC_TAG_COMMENT] = (eplan_df[[FUNCTION_TEXT, END_DEVICE_PART_NUMBER, CONVERTER_PART_NUMBER, END_DEVICE_FULL_DEVICE_TAG]].
                             fillna('').astype(str).agg(', '.join, axis=1))

# insert necessary values for ALXXXX channels that are disabled
SUBSTRING_CRITERIA = 'SED.IFM.AL1'
VALUE_TO_ASSIGN = 'Disabled'
cond_part_number = eplan_df[PART_NUMBER].str.contains(SUBSTRING_CRITERIA, na=False)
cond_eplan_is_nan = eplan_df[EPLAN_TYPE_IDENTIFIER].isna()
cond_channel_is_not_nan = eplan_df[CHANNEL].notna()  # .notna() is robust for this check
eplan_df.loc[cond_part_number & cond_eplan_is_nan & cond_channel_is_not_nan, EPLAN_TYPE_IDENTIFIER] = VALUE_TO_ASSIGN

# hardware map
hardware_map_df = pd.read_excel(HARDWARE_MAP_XLSX)

#clean up the type identifier column since people keep removing or adding spaces
hardware_map_df[EPLAN_TYPE_IDENTIFIER] = (
    hardware_map_df[EPLAN_TYPE_IDENTIFIER]
    .astype("string")
    .str.replace(r"\s+", "", regex=True)
    .str.lower()
)

eplan_df[EPLAN_TYPE_IDENTIFIER] = (
    eplan_df[EPLAN_TYPE_IDENTIFIER]
    .astype("string")
    .str.replace(r"\s+", "", regex=True)
    .str.lower()
)

hardware_map_df_dropparts = hardware_map_df.drop(columns=PART_NUMBER)
type_match_df = eplan_df.merge(
    hardware_map_df_dropparts.dropna(subset=[EPLAN_TYPE_IDENTIFIER]),
    on=EPLAN_TYPE_IDENTIFIER,
    how='left',
    indicator=True
)
matched_by_type = type_match_df[type_match_df['_merge'] == 'both']

unmatched_from_export = eplan_df.loc[type_match_df[type_match_df['_merge'] == 'left_only'].index]
part_match_df = unmatched_from_export.merge(
    hardware_map_df.drop(columns=[EPLAN_TYPE_IDENTIFIER]),
    on=PART_NUMBER,
    how='left',
    indicator=True
).set_index(unmatched_from_export.index)

# create the table matching by part and type
table = pd.concat([part_match_df, matched_by_type]).sort_index()

# indicate which rows didn't have a match and which ones need manual configuration later on
table['part number missing'] = table['_merge'] != "both"
table[HARDWARE_CONFIGURATION_REQUIRED] = ~table[EPLAN_TYPE_IDENTIFIER].isin(hardware_map_df[EPLAN_TYPE_IDENTIFIER])
table = table.drop(columns='_merge')
table[INPUT_ADDRESS_LENGTH] = table[INPUT_ADDRESS_LENGTH].astype('Int64')
table[OUTPUT_ADDRESS_LENGTH] = table[OUTPUT_ADDRESS_LENGTH].astype('Int64')

# alert user of rows that don't have templates (such as HMIs, then remove them)
nan_rows_mask = table['template'].isnull()

# 3. Select the rows to remove using the mask
rows_to_remove = table[nan_rows_mask]

# 4. Alert the user if any such rows exist
if not rows_to_remove.empty:
    print("\n--- Alert: Found rows with NaN in 'template'. Removing: ---")
    print(tabulate.tabulate(rows_to_remove, headers="keys", tablefmt="psql"))

    # 5. Remove the rows by selecting only the rows *without* NaN
    # The ~ tilde inverts the mask (selects rows where 'template' is NOT null)
    table = table[~nan_rows_mask]

else:
    print("\n--- No NaN rows found in 'template'. ---")
    table = table.copy()  # Proceed with the original DataFrame

# remove duplicate/unnecessary rows, mainly for AI/AO channels that come in with two rows instead of one
SUBSTRING_CONNECTION_NOT_USED = 'connection-notused'
KEY_COLUMNS = [FULL_DEVICE_TAG, SLOT_NUMBER, CHANNEL]

# 1. Separate the rows we *know* we want to keep (the "good" data)
# This handles the rule: "never drop a row that doesn't have the substring"
desired_rows = table[~table[EPLAN_TYPE_IDENTIFIER].str.contains(SUBSTRING_CONNECTION_NOT_USED, na=False)].copy()

# 2. Separate the rows that have the "connection-notused" substring (the "bad" data)
# These are the only rows that should ever be subject to a potential drop
undesired_rows = table[table[EPLAN_TYPE_IDENTIFIER].str.contains(SUBSTRING_CONNECTION_NOT_USED, na=False)].copy()


# 3. Apply the de-duplication logic *only* to the "bad" data frame
# If multiple "bad" rows exist for the same key, keep only one of them.
# The 'keep="first"' ensures we drop the *subsequent* duplicates within the undesired group.
if not undesired_rows.empty:
    cleaned_undesired_rows = undesired_rows.drop_duplicates(
        subset=KEY_COLUMNS,
        keep='first'
    )
else:
    cleaned_undesired_rows = undesired_rows


# 4. Combine the "good" data (which was never filtered by key) and the now-unique "bad" data
table = pd.concat([desired_rows, cleaned_undesired_rows], ignore_index=True)
table = table.reset_index(drop=True)




# uncomment to see result before doing more processing
# print(tabulate.tabulate(table, headers="keys", tablefmt="psql"))

# endregion

# ------------------------------------------------------------------------------------------------------------------------------------
# region Helper Functions
def get_address(length):
    result_ceil = math.ceil(length / 8)
    if result_ceil % 2 != 0:
        return result_ceil + 1
    else:
        return int(result_ceil)


def format_address(datatype, plcTagAddress):
    prefix_decimal_map = {
        # these get a prefix and no decimal
        'Byte': 'B', 'SInt': 'B', 'USInt': 'B',
        'Word': 'W', 'Int': 'W', 'UInt': 'W',
        'DWord': 'D', 'DInt': 'D', 'UDInt': 'D', 'Real': 'D',
    }
    prefix = prefix_decimal_map.get(datatype)
    if prefix is None:
        return str(float(plcTagAddress))
    else:
        return str(prefix + str(int(plcTagAddress)))


def get_next_plctag_address(channel, datatype, start_address):
    prefix_group_map = {
        '8': ['Byte', 'SInt', 'USInt'],
        '16': ['Word', 'Int', 'UInt'],
        '32': ['DWord', 'DInt', 'UDInt', 'Real'],
        '64': ['LWord', 'LInt', 'ULInt', 'LReal']
    }
    l = int()
    for length, data_types in prefix_group_map.items():
        if datatype in data_types:
            l = length
            break
        else:
            l = None

    if datatype == 'Bool':
        if channel < 8:
            return float(str(int(start_address)) + '.' + str(int(channel)))
        else:
            return float(str(int(start_address) + 1) + '.' + str(int(channel)))
    elif l is not None:
        return int(int(start_address) + int(channel) * int(l) / 8)
    else:
        return start_address


def channel_to_string(channel):
    if pd.isna(channel):
        return ""
    else:
        try:
            return '_' + str(int(channel))
        except ValueError:
            return ""


def replace_texts(template: str, replacements: dict[str, str]) -> str:
    for replacement_text, table_text in replacements.items():
        template = template.replace(replacement_text, str(table_text))
    return template


# endregion

# ------------------------------------------------------------------------------------------------------------------------------------
# region Build AML file

# start with a blank project
project_devices = str()
project_subnets = str()
project_links = str()
linkNumber = 1
subnetNumber = 1
# for each CPU
for index, row in table[table[CPU_NAME].isna()].iterrows():
    # blank tag table
    plc_tag_tables = str()

    # links
    table.loc[index, SUBNET_NUMBER] = subnetNumber
    subnetNumber += 1
    table.loc[index, SUBNET_UUID] = str(uuid.uuid4())

    table.loc[index, NODE_LINK_NUMBER] = linkNumber
    linkNumber += 1
    table.loc[index, NODE_UUID] = str(uuid.uuid4())

    table.loc[index, INTERFACE_LINK_NUMBER] = linkNumber
    linkNumber += 1
    table.loc[index, IO_SYSTEM_UUID] = str(uuid.uuid4())

    # cpu
    cpu_template = open(userTemplatePath + table.loc[index, TEMPLATE], 'r', encoding='utf-8').read()
    cpu = replace_texts(cpu_template, {
        FULL_DEVICE_TAG: table.loc[index, FULL_DEVICE_TAG],
        STATION_ID: table.loc[index, STATION_ID],
        NODE_UUID: table.loc[index, NODE_UUID],
        IO_SYSTEM_UUID: table.loc[index, IO_SYSTEM_UUID],
        TYPE_IDENTIFIER: table.loc[index, TYPE_IDENTIFIER],
        TYPE_IDENTIFIER_1: str(table.loc[index, TYPE_IDENTIFIER_1])
    })

    # mark for IO check out
    table.loc[index, IO_CHECK_OUT] = 'station'

    # cpu memory allocation
    inputAddress = int(0)
    outputAddress = int(0)

    # address
    address = str()

    # plc tags
    plcTag_inputs = str()
    plcTag_outputs = str()

    # for cpus that have modules, get their modules
    if TEMPLATE_SLOT_MODULES in cpu:
        # for cpus that have modules, get their modules
        module_rows = table[(table[CPU_NAME] == row[FULL_DEVICE_TAG]) & (table[STATION_ID] == row[FULL_DEVICE_TAG])].groupby(SLOT_NUMBER)
        group_index = module_rows.cumcount()

        modules = str()
        address = str()
        # for each module that needs to be slotted in, build up the module
        for module_id, module_group_df in module_rows:
            for module_index, module_row in module_group_df.iterrows():

                # each module needs address info
                if 0 == group_index.loc[module_index]:

                    if not pd.isna(module_row[INPUT_ADDRESS_LENGTH]) and not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                        table.loc[module_index, INPUT_ADDRESS] = str(int(inputAddress))
                        inputAddress += get_address(module_row[INPUT_ADDRESS_LENGTH])
                        table.loc[module_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                        outputAddress += get_address(module_row[OUTPUT_ADDRESS_LENGTH])

                        address = replace_texts(address_inputOutput_template, {
                            INPUT_ADDRESS: str(table.loc[module_index, INPUT_ADDRESS]),
                            INPUT_ADDRESS_LENGTH: str(table.loc[module_index, INPUT_ADDRESS_LENGTH]),
                            OUTPUT_ADDRESS: str(table.loc[module_index, OUTPUT_ADDRESS]),
                            OUTPUT_ADDRESS_LENGTH: str(table.loc[module_index, OUTPUT_ADDRESS_LENGTH])
                        })

                    elif not pd.isna(module_row[INPUT_ADDRESS_LENGTH]):
                        table.loc[module_index, INPUT_ADDRESS] = str(int(inputAddress))
                        inputAddress += get_address(module_row[INPUT_ADDRESS_LENGTH])

                        address = replace_texts(address_input_template, {
                            INPUT_ADDRESS: str(table.loc[module_index, INPUT_ADDRESS]),
                            INPUT_ADDRESS_LENGTH: str(table.loc[module_index, INPUT_ADDRESS_LENGTH])
                        })

                    elif not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                        table.loc[module_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                        outputAddress += get_address(module_row[OUTPUT_ADDRESS_LENGTH])

                        # pick back up here and use the replacement texts function, then see about replacing the address/plc tag sections with a function (potential reduction 200->50)
                        address = replace_texts(address_output_template, {
                            OUTPUT_ADDRESS: str(table.loc[module_index, OUTPUT_ADDRESS]),
                            OUTPUT_ADDRESS_LENGTH: str(table.loc[module_index, OUTPUT_ADDRESS_LENGTH])
                        })

                    module_template = open(userTemplatePath + table.loc[module_index, TEMPLATE], 'r', encoding='utf-8').read()

                    module = replace_texts(module_template, {
                        FULL_DEVICE_TAG: table.loc[module_index, FULL_DEVICE_TAG],
                        TYPE_IDENTIFIER: table.loc[module_index, TYPE_IDENTIFIER],
                        SLOT_NUMBER: str(int(table.loc[module_index, SLOT_NUMBER])),
                        TEMPLATE_SLOT_ADDRESS: address
                    })

                    modules = modules + module

                # every row needs unique plc tags
                plctag_input = float()
                plctag_output = float()
                if not pd.isna(module_row[INPUT_ADDRESS_LENGTH]):
                    plctag_input = get_next_plctag_address(group_index.loc[module_index], table.loc[module_index, INPUT_PLC_TAG_DATA_TYPE], table.loc[module_group_df.iloc[0].name, INPUT_ADDRESS])
                    table.loc[module_index, INPUT_PLC_TAG_ADDRESS] = format_address(table.loc[module_index, INPUT_PLC_TAG_DATA_TYPE], plctag_input)
                    table.loc[module_index, INPUT_PLC_TAG_NAME] = module_row[FULL_DEVICE_TAG] + channel_to_string(module_row[CHANNEL]) + '_IN'

                    plcTag_inputs = plcTag_inputs + replace_texts(plcTag_input_template, {
                        INPUT_PLC_TAG_ADDRESS: table.loc[module_index, INPUT_PLC_TAG_ADDRESS],
                        INPUT_PLC_TAG_NAME: table.loc[module_index, INPUT_PLC_TAG_NAME],
                        INPUT_PLC_TAG_DATA_TYPE: str(table.loc[module_index, INPUT_PLC_TAG_DATA_TYPE]),
                        PLC_TAG_COMMENT: xml.sax.saxutils.escape(str(table.loc[module_index, PLC_TAG_COMMENT]))
                    })

                if not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                    plctag_output = get_next_plctag_address(group_index.loc[module_index], table.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE], table.loc[module_group_df.iloc[0].name, OUTPUT_ADDRESS])
                    table.loc[module_index, OUTPUT_PLC_TAG_ADDRESS] = format_address(table.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE], plctag_output)
                    table.loc[module_index, OUTPUT_PLC_TAG_NAME] = module_row[FULL_DEVICE_TAG] + channel_to_string(module_row[CHANNEL]) + '_OUT'

                    plcTag_outputs = plcTag_outputs + replace_texts(plcTag_output_template, {
                        OUTPUT_PLC_TAG_ADDRESS: table.loc[module_index, OUTPUT_PLC_TAG_ADDRESS],
                        OUTPUT_PLC_TAG_NAME: table.loc[module_index, OUTPUT_PLC_TAG_NAME],
                        OUTPUT_PLC_TAG_DATA_TYPE: str(table.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE]),
                        PLC_TAG_COMMENT: xml.sax.saxutils.escape(str(table.loc[module_index, PLC_TAG_COMMENT]))
                    })

        # modules
        cpu = cpu.replace(TEMPLATE_SLOT_MODULES, modules)
        # plc tags
        plc_tag_table = plc_tag_table_template
        plc_tag_table = plc_tag_table.replace(STATION_ID, table.loc[index, STATION_ID])
        plc_tag_table = plc_tag_table.replace(TEMPLATE_SLOT_PLC_TAGS, plcTag_inputs + plcTag_outputs)
        plc_tag_tables = plc_tag_tables + plc_tag_table

    # get stations that belong to CPU but not any modules that belong to the cpu itself
    stations = table[(table[CPU_NAME] == row[FULL_DEVICE_TAG]) & (table[STATION_ID] != row[FULL_DEVICE_TAG])].groupby(STATION_ID)

    # for each station
    for station_id, station_group_df in stations:
        # interface and subnet links (the interface row is where station ID = full device tag)
        match_series = station_group_df[STATION_ID] == station_group_df[FULL_DEVICE_TAG]
        first_row_index = station_group_df[match_series].index[0]
        first_row_value = station_group_df.loc[first_row_index]

        table.loc[first_row_index, NODE_LINK_NUMBER] = linkNumber
        linkNumber += 1
        table.loc[first_row_index, NODE_UUID] = str(uuid.uuid4())
        table.loc[first_row_index, SUBNET_UUID] = table.at[index, SUBNET_UUID]

        table.loc[first_row_index, INTERFACE_LINK_NUMBER] = linkNumber
        linkNumber += 1
        table.loc[first_row_index, INTERFACE_UUID] = str(uuid.uuid4())
        table.loc[first_row_index, IO_SYSTEM_UUID] = table.at[index, IO_SYSTEM_UUID]

        # build station
        station_template = open(userTemplatePath + table.loc[first_row_index, TEMPLATE], 'r', encoding='utf-8').read()
        station = replace_texts(station_template, {
            FULL_DEVICE_TAG: table.loc[first_row_index, FULL_DEVICE_TAG],
            STATION_ID: table.loc[first_row_index, STATION_ID],
            INTERFACE_UUID: str(table.loc[first_row_index, INTERFACE_UUID]),
            NODE_UUID: table.loc[first_row_index, NODE_UUID],
            TYPE_IDENTIFIER: str(table.loc[first_row_index, TYPE_IDENTIFIER])
        })

        # mark for IO check out
        table.loc[first_row_index, IO_CHECK_OUT] = 'station'

        # new addresses for each station
        address = str()
        # new plc tags for each station
        plcTag_inputs = str()
        plcTag_outputs = str()

        if not pd.isna(first_row_value[INPUT_ADDRESS_LENGTH]) and not pd.isna(first_row_value[OUTPUT_ADDRESS_LENGTH]):
            table.loc[first_row_index, INPUT_ADDRESS] = str(int(inputAddress))
            inputAddress += get_address(first_row_value[INPUT_ADDRESS_LENGTH])
            table.loc[first_row_index, OUTPUT_ADDRESS] = str(int(outputAddress))
            outputAddress += get_address(first_row_value[OUTPUT_ADDRESS_LENGTH])

            address = replace_texts(address_inputOutput_template, {
                INPUT_ADDRESS: str(table.loc[first_row_index, INPUT_ADDRESS]),
                INPUT_ADDRESS_LENGTH: str(table.loc[first_row_index, INPUT_ADDRESS_LENGTH]),
                OUTPUT_ADDRESS: str(table.loc[first_row_index, OUTPUT_ADDRESS]),
                OUTPUT_ADDRESS_LENGTH: str(table.loc[first_row_index, OUTPUT_ADDRESS_LENGTH])
            })
            station = station.replace(TEMPLATE_SLOT_ADDRESS, address)
        elif not pd.isna(first_row_value[INPUT_ADDRESS_LENGTH]):
            table.loc[first_row_index, INPUT_ADDRESS] = str(int(inputAddress))
            inputAddress += get_address(first_row_value[INPUT_ADDRESS_LENGTH])

            address = replace_texts(address_input_template, {
                INPUT_ADDRESS: str(table.loc[first_row_index, INPUT_ADDRESS]),
                INPUT_ADDRESS_LENGTH: str(table.loc[first_row_index, INPUT_ADDRESS_LENGTH])
            })
            station = station.replace(TEMPLATE_SLOT_ADDRESS, address)
        elif not pd.isna(first_row_value[OUTPUT_ADDRESS_LENGTH]):
            table.loc[first_row_index, OUTPUT_ADDRESS] = str(int(outputAddress))
            outputAddress += get_address(first_row_value[OUTPUT_ADDRESS_LENGTH])

            address = replace_texts(address_output_template, {
                OUTPUT_ADDRESS: str(table.loc[first_row_index, OUTPUT_ADDRESS]),
                OUTPUT_ADDRESS_LENGTH: str(table.loc[first_row_index, OUTPUT_ADDRESS_LENGTH])
            })
            station = station.replace(TEMPLATE_SLOT_ADDRESS, address)

        # stations that are defined by a single row
        if not pd.isna(first_row_value[INPUT_ADDRESS_LENGTH]):
            table.loc[first_row_index, INPUT_PLC_TAG_ADDRESS] = format_address(table.loc[first_row_index, INPUT_PLC_TAG_DATA_TYPE], table.loc[first_row_index, INPUT_ADDRESS])
            table.loc[first_row_index, INPUT_PLC_TAG_NAME] = first_row_value[FULL_DEVICE_TAG] + channel_to_string(first_row_value[CHANNEL]) + '_IN'

            plcTag_inputs = plcTag_inputs + replace_texts(plcTag_input_template, {
                INPUT_PLC_TAG_ADDRESS: str(table.loc[first_row_index, INPUT_PLC_TAG_ADDRESS]),
                INPUT_PLC_TAG_NAME: table.loc[first_row_index, INPUT_PLC_TAG_NAME],
                INPUT_PLC_TAG_DATA_TYPE: str(table.loc[first_row_index, INPUT_PLC_TAG_DATA_TYPE]),
                PLC_TAG_COMMENT: xml.sax.saxutils.escape(str(table.loc[first_row_index, PLC_TAG_COMMENT]))
            })
        if not pd.isna(first_row_value[OUTPUT_ADDRESS_LENGTH]):
            table.loc[first_row_index, OUTPUT_PLC_TAG_ADDRESS] = format_address(table.loc[first_row_index, OUTPUT_PLC_TAG_DATA_TYPE], table.loc[first_row_index, OUTPUT_ADDRESS])
            table.loc[first_row_index, OUTPUT_PLC_TAG_NAME] = first_row_value[FULL_DEVICE_TAG] + channel_to_string(first_row_value[CHANNEL]) + '_OUT'

            plcTag_outputs = plcTag_outputs + replace_texts(plcTag_output_template, {
                OUTPUT_PLC_TAG_ADDRESS: str(table.loc[first_row_index, OUTPUT_PLC_TAG_ADDRESS]),
                OUTPUT_PLC_TAG_NAME: table.loc[first_row_index, OUTPUT_PLC_TAG_NAME],
                OUTPUT_PLC_TAG_DATA_TYPE: str(table.loc[first_row_index, OUTPUT_PLC_TAG_DATA_TYPE]),
                PLC_TAG_COMMENT: xml.sax.saxutils.escape(str(table.loc[first_row_index, PLC_TAG_COMMENT]))
            })

        if not pd.isna(first_row_value[TYPE_IDENTIFIER_1]):
            station = station.replace(TYPE_IDENTIFIER_1, str(table.loc[first_row_index, TYPE_IDENTIFIER_1]))

        # stations that have modules, get their modules (for example ET200SPs)
        if TEMPLATE_SLOT_MODULES in station:

            # get rows modules that belong to station that has modules
            module_rows = station_group_df.iloc[1:].groupby(SLOT_NUMBER)
            group_index = module_rows.cumcount()

            modules = str()
            address = str()
            # for each module that needs to be slotted in, build up the module (for example ET200SP cards)
            for module_id, module_group_df in module_rows:
                for module_index, module_row in module_group_df.iterrows():
                    if 0 == group_index.loc[module_index]:

                        if not pd.isna(module_row[INPUT_ADDRESS_LENGTH]) and not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                            table.loc[module_index, INPUT_ADDRESS] = str(int(inputAddress))
                            inputAddress += get_address(module_row[INPUT_ADDRESS_LENGTH])
                            table.loc[module_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                            outputAddress += get_address(module_row[OUTPUT_ADDRESS_LENGTH])

                            address = address_inputOutput_template.replace(INPUT_ADDRESS, str(table.loc[module_index, INPUT_ADDRESS]))
                            address = address.replace(INPUT_ADDRESS_LENGTH, str(table.loc[module_index, INPUT_ADDRESS_LENGTH]))
                            address = address.replace(OUTPUT_ADDRESS, str(table.loc[module_index, OUTPUT_ADDRESS]))
                            address = address.replace(OUTPUT_ADDRESS_LENGTH, str(table.loc[module_index, OUTPUT_ADDRESS_LENGTH]))

                        elif not pd.isna(module_row[INPUT_ADDRESS_LENGTH]):
                            table.loc[module_index, INPUT_ADDRESS] = str(int(inputAddress))
                            inputAddress += get_address(module_row[INPUT_ADDRESS_LENGTH])

                            address = address_input_template.replace(INPUT_ADDRESS, str(table.loc[module_index, INPUT_ADDRESS]))
                            address = address.replace(INPUT_ADDRESS_LENGTH, str(table.loc[module_index, INPUT_ADDRESS_LENGTH]))


                        elif not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                            table.loc[module_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                            outputAddress += get_address(module_row[OUTPUT_ADDRESS_LENGTH])

                            address = address_output_template.replace(OUTPUT_ADDRESS, str(table.loc[module_index, OUTPUT_ADDRESS]))
                            address = address.replace(OUTPUT_ADDRESS_LENGTH, str(int(table.loc[module_index, OUTPUT_ADDRESS_LENGTH])))

                        module_template = open(userTemplatePath + table.loc[module_index, TEMPLATE], 'r', encoding='utf-8').read()
                        module = module_template.replace(FULL_DEVICE_TAG, table.loc[module_index, FULL_DEVICE_TAG])
                        module = module.replace(TYPE_IDENTIFIER, table.loc[module_index, TYPE_IDENTIFIER])
                        module = module.replace(SLOT_NUMBER, str(int(table.loc[module_index, SLOT_NUMBER])))
                        module = module.replace(TEMPLATE_SLOT_ADDRESS, address)
                        modules = modules + module

                    # every row needs unique plc tags
                    plctag_input = float()
                    plctag_output = float()
                    if not pd.isna(module_row[INPUT_ADDRESS_LENGTH]):
                        plctag_input = get_next_plctag_address(group_index.loc[module_index], table.loc[module_index, INPUT_PLC_TAG_DATA_TYPE], table.loc[module_group_df.iloc[0].name, INPUT_ADDRESS])
                        table.loc[module_index, INPUT_PLC_TAG_ADDRESS] = format_address(table.loc[module_index, INPUT_PLC_TAG_DATA_TYPE], plctag_input)
                        table.loc[module_index, INPUT_PLC_TAG_NAME] = module_row[FULL_DEVICE_TAG] + channel_to_string(module_row[CHANNEL]) + '_IN'

                        plcTag_inputs = plcTag_inputs + plcTag_input_template.replace(INPUT_PLC_TAG_ADDRESS, table.loc[module_index, INPUT_PLC_TAG_ADDRESS])
                        plcTag_inputs = plcTag_inputs.replace(INPUT_PLC_TAG_NAME, table.loc[module_index, INPUT_PLC_TAG_NAME])
                        plcTag_inputs = plcTag_inputs.replace(INPUT_PLC_TAG_DATA_TYPE, str(table.loc[module_index, INPUT_PLC_TAG_DATA_TYPE]))
                        plcTag_inputs = plcTag_inputs.replace(PLC_TAG_COMMENT, xml.sax.saxutils.escape(str(table.loc[module_index, PLC_TAG_COMMENT])))

                    if not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                        plctag_output = get_next_plctag_address(group_index.loc[module_index], table.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE], table.loc[module_group_df.iloc[0].name, OUTPUT_ADDRESS])
                        table.loc[module_index, OUTPUT_PLC_TAG_ADDRESS] = format_address(table.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE], plctag_output)
                        table.loc[module_index, OUTPUT_PLC_TAG_NAME] = module_row[FULL_DEVICE_TAG] + channel_to_string(module_row[CHANNEL]) + '_OUT'

                        plcTag_outputs = plcTag_outputs + plcTag_output_template.replace(OUTPUT_PLC_TAG_ADDRESS, str(table.loc[module_index, OUTPUT_PLC_TAG_ADDRESS]))
                        plcTag_outputs = plcTag_outputs.replace(OUTPUT_PLC_TAG_NAME, table.loc[module_index, OUTPUT_PLC_TAG_NAME])
                        plcTag_outputs = plcTag_outputs.replace(OUTPUT_PLC_TAG_DATA_TYPE, table.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE])
                        plcTag_outputs = plcTag_outputs.replace(PLC_TAG_COMMENT, xml.sax.saxutils.escape(table.loc[module_index, PLC_TAG_COMMENT]))

            # modules
            station = station.replace(TEMPLATE_SLOT_MODULES, modules)

        # for each module that doesn't need to be slotted in (for example AL1303 channels)
        else:
            subsequent_iterator = station_group_df.iloc[1:].iterrows()
            subsequent_df = station_group_df.iloc[1:]
            shared_channel_dict = {}
            for subsequent_index, subsequent_row in subsequent_iterator:

                address = str()
                if not pd.isna(subsequent_row[INPUT_ADDRESS_LENGTH]) and not pd.isna(subsequent_row[OUTPUT_ADDRESS_LENGTH]):
                    table.loc[subsequent_index, INPUT_ADDRESS] = str(int(inputAddress))
                    inputAddress += get_address(subsequent_row[INPUT_ADDRESS_LENGTH])
                    table.loc[subsequent_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                    outputAddress += get_address(subsequent_row[OUTPUT_ADDRESS_LENGTH])

                    address = address_inputOutput_template.replace(INPUT_ADDRESS, table.loc[subsequent_index, INPUT_ADDRESS])
                    address = address.replace(INPUT_ADDRESS_LENGTH, str(int(table.loc[subsequent_index, INPUT_ADDRESS_LENGTH])))
                    address = address.replace(OUTPUT_ADDRESS, table.loc[subsequent_index, OUTPUT_ADDRESS])
                    address = address.replace(OUTPUT_ADDRESS_LENGTH, str(int(table.loc[subsequent_index, OUTPUT_ADDRESS_LENGTH])))

                elif not pd.isna(subsequent_row[INPUT_ADDRESS_LENGTH]):
                    table.loc[subsequent_index, INPUT_ADDRESS] = str(int(inputAddress))
                    inputAddress += get_address(subsequent_row[INPUT_ADDRESS_LENGTH])

                    address = address_input_template.replace(INPUT_ADDRESS, table.loc[subsequent_index, INPUT_ADDRESS])
                    address = address.replace(INPUT_ADDRESS_LENGTH, str(int(table.loc[subsequent_index, INPUT_ADDRESS_LENGTH])))

                elif not pd.isna(subsequent_row[OUTPUT_ADDRESS_LENGTH]):
                    table.loc[subsequent_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                    outputAddress += get_address(subsequent_row[OUTPUT_ADDRESS_LENGTH])

                    address = address_output_template.replace(OUTPUT_ADDRESS, table.loc[subsequent_index, OUTPUT_ADDRESS])
                    address = address.replace(OUTPUT_ADDRESS_LENGTH, str(int(table.loc[subsequent_index, OUTPUT_ADDRESS_LENGTH])))

                # shared channel exception, does this channel number match others. If so keep track
                shared_channel = ''
                shared_channel_df = subsequent_df.drop(subsequent_index)
                if shared_channel_df[CHANNEL].isin([subsequent_row[CHANNEL]]).any():

                    if subsequent_row[CHANNEL] not in shared_channel_dict:
                        shared_channel_dict[subsequent_row[CHANNEL]] = 0
                    else:
                        shared_channel_dict[subsequent_row[CHANNEL]] += 1

                    shared_channel = '.' + str(shared_channel_dict[subsequent_row[CHANNEL]])

                if not pd.isna(subsequent_row[INPUT_ADDRESS_LENGTH]):
                    table.loc[subsequent_index, INPUT_PLC_TAG_ADDRESS] = format_address(table.loc[subsequent_index, INPUT_PLC_TAG_DATA_TYPE], table.loc[subsequent_index, INPUT_ADDRESS])
                    table.loc[subsequent_index, INPUT_PLC_TAG_NAME] = subsequent_row[FULL_DEVICE_TAG] + channel_to_string(subsequent_row[CHANNEL]) + shared_channel + '_IN'

                    plcTag_inputs = plcTag_inputs + plcTag_input_template.replace(INPUT_PLC_TAG_ADDRESS, table.loc[subsequent_index, INPUT_PLC_TAG_ADDRESS])
                    plcTag_inputs = plcTag_inputs.replace(INPUT_PLC_TAG_NAME, table.loc[subsequent_index, INPUT_PLC_TAG_NAME])
                    plcTag_inputs = plcTag_inputs.replace(INPUT_PLC_TAG_DATA_TYPE, table.loc[subsequent_index, INPUT_PLC_TAG_DATA_TYPE])
                    plcTag_inputs = plcTag_inputs.replace(PLC_TAG_COMMENT, xml.sax.saxutils.escape(table.loc[subsequent_index, PLC_TAG_COMMENT]))

                if not pd.isna(subsequent_row[OUTPUT_ADDRESS_LENGTH]):
                    table.loc[subsequent_index, OUTPUT_PLC_TAG_ADDRESS] = format_address(table.loc[subsequent_index, OUTPUT_PLC_TAG_DATA_TYPE], table.loc[subsequent_index, OUTPUT_ADDRESS])
                    table.loc[subsequent_index, OUTPUT_PLC_TAG_NAME] = subsequent_row[FULL_DEVICE_TAG] + channel_to_string(subsequent_row[CHANNEL]) + shared_channel + '_OUT'

                    plcTag_outputs = plcTag_outputs + plcTag_output_template.replace(OUTPUT_PLC_TAG_ADDRESS, table.loc[subsequent_index, OUTPUT_PLC_TAG_ADDRESS])
                    plcTag_outputs = plcTag_outputs.replace(OUTPUT_PLC_TAG_NAME, table.loc[subsequent_index, OUTPUT_PLC_TAG_NAME])
                    plcTag_outputs = plcTag_outputs.replace(OUTPUT_PLC_TAG_DATA_TYPE, table.loc[subsequent_index, OUTPUT_PLC_TAG_DATA_TYPE])
                    plcTag_outputs = plcTag_outputs.replace(PLC_TAG_COMMENT, xml.sax.saxutils.escape(table.loc[subsequent_index, PLC_TAG_COMMENT]))

                # replace the first instance in the station using the channel info
                station = station.replace(TEMPLATE_SLOT_ADDRESS, address, 1)
                station = station.replace(TYPE_IDENTIFIER_1, str(table.loc[subsequent_index, TYPE_IDENTIFIER_1]), 1)

        # plc tags
        plc_tag_table = plc_tag_table_template
        plc_tag_table = plc_tag_table.replace(STATION_ID, table.loc[first_row_index, STATION_ID])
        plc_tag_table = plc_tag_table.replace(TEMPLATE_SLOT_PLC_TAGS, plcTag_inputs + plcTag_outputs)
        plc_tag_tables = plc_tag_tables + plc_tag_table
        # add stations (devices) together
        project_devices = station + project_devices

        # links
        project_link_interfaceToIoSystem = project_link_interfaceToIoSystem_template.replace(INTERFACE_LINK_NUMBER, str(table.loc[first_row_index, INTERFACE_LINK_NUMBER]))
        project_link_interfaceToIoSystem = project_link_interfaceToIoSystem.replace(INTERFACE_UUID, table.loc[first_row_index, INTERFACE_UUID])
        project_link_interfaceToIoSystem = project_link_interfaceToIoSystem.replace(IO_SYSTEM_UUID, str(table.loc[first_row_index, IO_SYSTEM_UUID]))
        project_link_nodeToSubnet = project_link_nodeToSubnet_template.replace(NODE_LINK_NUMBER, str(table.loc[first_row_index, NODE_LINK_NUMBER]))
        project_link_nodeToSubnet = project_link_nodeToSubnet.replace(NODE_UUID, table.loc[first_row_index, NODE_UUID])
        project_link_nodeToSubnet = project_link_nodeToSubnet.replace(SUBNET_UUID, str(table.loc[first_row_index, SUBNET_UUID]))
        project_links = project_link_nodeToSubnet + project_link_interfaceToIoSystem + project_links

    # subnet
    project_subnet = project_subnet_template.replace(SUBNET_UUID, table.loc[index, SUBNET_UUID])
    project_subnet = project_subnet.replace(SUBNET_NUMBER, str(subnetNumber))
    project_subnets = project_subnets + project_subnet

    # cpu
    cpu = cpu.replace(TEMPLATE_SLOT_PLC_TAG_TABLES, plc_tag_tables)
    project_devices = cpu + project_devices

    # links
    project_link_nodeToSubnet = project_link_nodeToSubnet_template.replace(NODE_LINK_NUMBER, str(table.loc[index, NODE_LINK_NUMBER]))
    project_link_nodeToSubnet = project_link_nodeToSubnet.replace(NODE_UUID, table.loc[index, NODE_UUID])
    project_link_nodeToSubnet = project_link_nodeToSubnet.replace(SUBNET_UUID, table.loc[index, SUBNET_UUID])
    project_links = project_links + project_link_nodeToSubnet

# insert into the project template
project = project_template.replace(TEMPLATE_SLOT_SUBNETS, project_subnets)
project = project.replace(TEMPLATE_SLOT_DEVICES, project_devices)
project = project.replace(TEMPLATE_SLOT_LINKS, project_links)

# final clean up tasks and format
while NEW_UUID in project:
    new_unique_id = str(uuid.uuid4())
    project = project.replace(NEW_UUID, new_unique_id, 1)

# print the result in table form for debugging
# print(tabulate.tabulate(result, headers="keys", tablefmt="psql"))


# print the project and save the file, format it pretty first
dom = xml.dom.minidom.parseString(project)
pretty_xml = dom.toprettyxml(indent="  ")
cleaned_xml = re.sub(r'^\s*$\n', '', pretty_xml, flags=re.MULTILINE)
cleaned_xml = cleaned_xml.replace('\ufeff', '')
# print(cleaned_xml)
open(GENERATED_PROJECT, 'w', encoding='utf-8').write(cleaned_xml)

table.to_csv(GENERATED_TABLE, index=False)


# endregion

# ------------------------------------------------------------------------------------------------------------------------------------
# region Helper functions
def append_suffix_to_non_nan_duplicates(df, column_name):
    # 1. Create the cumulative counts for non-NaN values (dropna=True is implicit here)
    cum_count = df.groupby(column_name).cumcount()

    # 2. Identify the specific indices where duplicates occur (count > 0)
    is_duplicate_count = (cum_count > 0)

    # 3. Build the suffixes Series (e.g., '_2', '_3')
    # .reindex aligns it to the original DF index, filling non-duplicates/NaNs with empty strings ('')
    suffixes = ('_' + (cum_count + 1).astype(str)).reindex(df.index, fill_value='')

    # 4. Create the final modification mask: Is it a duplicate AND is it NOT NaN?
    mask = is_duplicate_count.reindex(df.index, fill_value=False) & df[column_name].notna()

    # 5. Ensure the column is of 'object' type to mix strings and nans
    #    (pandas often automatically handles this during the merge, but this is explicit)
    df[column_name] = df[column_name].astype(object)

    # 6. Use .loc to modify ONLY those specific rows that meet the mask criteria
    df.loc[mask, column_name] = df.loc[mask, column_name].astype(str) + suffixes.loc[mask]

    return df


# endregion

# ------------------------------------------------------------------------------------------------------------------------------------
# region Build external source code files
# This section will add more information to the generated table to create *.scl or *.db files
# Each row needs some additional information
# For each CPU, make a "CAEX_IMPORT.scl" file
# Then make *.db files for each row
# New columns of "data block file name", {{DATA BLOCK NAME}}, and {{FUNCTION BLOCK TYPE}} need to be added to the table
# 1. Create the "data block file name" by concatenating "cpu name" and "function text" by "_"
# 2. Create the {{DATA BLOCK NAME}} by mapping it to "function text"
# 3. Create the {{FUNCTION BLOCK TYPE}} by using the software_map.xlsx,
#   - First search by "end device part number" and "converter part number" else
#   - Search by part number and eplan type identifier else
#   - Search by {{INPUT PLC TAG DATA TYPE}} and {{OUTPUT PLC TAG DATA TYPE}}
#   - set as nan and mark as "Software Configuration Required" as TRUE.
#   - Map "Software Configuration Required" to table
# 4. Create the *.db file from parts 1. through 3. Also add a comment in the block with the {{OUTPUT PLC TAG ADDRESS}} and {{OUTPUT PLC TAG NAME}}.
#    Optionally add more db configuration info later (like normally open or closed).
# 5. Edit the "CAEX_IMPORT.scl" file. Add a line calling the *.db using the {{DATA BLOCK NAME}}, {{OUTPUT PLC TAG ADDRESS}}, {{OUTPUT PLC TAG NAME}}

# prep data for comparison, replace nan with 'none' string
NONE_COMPARE = 'none'
table[CONVERTER_PART_NUMBER] = table[CONVERTER_PART_NUMBER].replace('No Converter', NONE_COMPARE)
table[CONVERTER_PART_NUMBER] = table[CONVERTER_PART_NUMBER].replace(np.nan, NONE_COMPARE)
table[END_DEVICE_PART_NUMBER] = table[END_DEVICE_PART_NUMBER].replace(np.nan, NONE_COMPARE)
table[INPUT_PLC_TAG_DATA_TYPE] = table[INPUT_PLC_TAG_DATA_TYPE].replace(np.nan, NONE_COMPARE)
table[OUTPUT_PLC_TAG_DATA_TYPE] = table[OUTPUT_PLC_TAG_DATA_TYPE].replace(np.nan, NONE_COMPARE)
table[EPLAN_TYPE_IDENTIFIER] = table[EPLAN_TYPE_IDENTIFIER].replace(np.nan, NONE_COMPARE)

# prep data for ignoring, replace 'Spare' with nan string
table[FUNCTION_TEXT] = table[FUNCTION_TEXT].replace('Spare', np.nan)

softwareMap_df = pd.read_excel(SOFTWARE_MAP_XLSX)
softwareMap_df = softwareMap_df.replace(np.nan, NONE_COMPARE)

softwareMap_df[EPLAN_TYPE_IDENTIFIER] = (
    softwareMap_df[EPLAN_TYPE_IDENTIFIER]
    .astype("string")
    .str.replace(r"\s+", "", regex=True)
    .str.lower()
)

# combined look up key
softwareMap_df[PART_NUMBER_AND_CONVERTER] = (
        softwareMap_df[END_DEVICE_PART_NUMBER].astype(str) +
        softwareMap_df[CONVERTER_PART_NUMBER].astype(str)
)

table[PART_NUMBER_AND_CONVERTER] = (
        table[END_DEVICE_PART_NUMBER].astype(str) +
        table[CONVERTER_PART_NUMBER].astype(str)
)
# 1. Sort the table by CPU_NAME alphabetically first, then maybe by FUNCTION_TEXT second
table = table.sort_values(by=[CPU_NAME, STATION_ID, FULL_DEVICE_TAG], ascending=[True, True, True])

# handle duplicate funciton text
append_suffix_to_non_nan_duplicates(table, FUNCTION_TEXT)

# print(tabulate.tabulate(table, headers="keys", tablefmt="psql"))

# process by CPU
cpu_groups = table.groupby(CPU_NAME)
for cpu_name, cpu_df in cpu_groups:
    # for each CPU make a new instance calls string to put in the main ob
    ob_idb_calls = str()
    idbs = str()
    station_id = str()
    for index, row in cpu_df.iterrows():

        # must have function text and a plc tag to make a call
        # some are not used, don't make software
        function_text_str = str(row[FUNCTION_TEXT]).lower()
        is_not_used = "not used" in function_text_str

        if pd.notna(row[FUNCTION_TEXT]) and (pd.notna(row[INPUT_PLC_TAG_NAME]) or pd.notna(row[OUTPUT_PLC_TAG_NAME])) and (not is_not_used):
            table.loc[index, IO_CHECK_OUT] = str(table.loc[index, IO_CHECK_OUT]) + 'end device'
            # new instance db and call for each row
            ob_idb_call = str()
            db = str()

            if pd.notna(row[INPUT_PLC_TAG_NAME]) and pd.notna(row[OUTPUT_PLC_TAG_NAME]):
                ob_idb_call = ob_idb_call_input_output_template.replace(INPUT_PLC_TAG_NAME, row[INPUT_PLC_TAG_NAME])
                ob_idb_call = ob_idb_call.replace(OUTPUT_PLC_TAG_NAME, row[OUTPUT_PLC_TAG_NAME])
                ob_idb_call = ob_idb_call.replace(DATA_BLOCK_NAME, str(row[FUNCTION_TEXT]))

            elif pd.notna(row[INPUT_PLC_TAG_NAME]):
                ob_idb_call = ob_idb_call_input_template.replace(INPUT_PLC_TAG_NAME, row[INPUT_PLC_TAG_NAME])
                ob_idb_call = ob_idb_call.replace(DATA_BLOCK_NAME, str(row[FUNCTION_TEXT]))

            elif pd.notna(row[OUTPUT_PLC_TAG_NAME]):
                ob_idb_call = ob_idb_call_output_template.replace(OUTPUT_PLC_TAG_NAME, row[OUTPUT_PLC_TAG_NAME])
                ob_idb_call = ob_idb_call.replace(DATA_BLOCK_NAME, str(row[FUNCTION_TEXT]))

            # look up masks

            match_mask_part_number = (
                    (softwareMap_df[PART_NUMBER_AND_CONVERTER].astype(str) == str(row[PART_NUMBER_AND_CONVERTER])) &
                    ((NONE_COMPARE + NONE_COMPARE) != str(row[PART_NUMBER_AND_CONVERTER]))
            )

            match_mask_eplan_type_identifier = (
                    (softwareMap_df[EPLAN_TYPE_IDENTIFIER].astype(str) == str(row[EPLAN_TYPE_IDENTIFIER])) &
                    (NONE_COMPARE != str(row[EPLAN_TYPE_IDENTIFIER])) &
                    (NONE_COMPARE != str(softwareMap_df[EPLAN_TYPE_IDENTIFIER]))
            )

            match_mask_data_type = ((softwareMap_df[INPUT_PLC_TAG_DATA_TYPE].astype(str) == str(row[INPUT_PLC_TAG_DATA_TYPE])) &
                                    (softwareMap_df[OUTPUT_PLC_TAG_DATA_TYPE].astype(str) == str(row[OUTPUT_PLC_TAG_DATA_TYPE])))

            if match_mask_part_number.any():
                matched_rows = softwareMap_df[match_mask_part_number]
                function_block_type = matched_rows[FUNCTION_BLOCK_TYPE].iloc[0]

                table.loc[index, DATA_BLOCK_NAME] = str(row[FUNCTION_TEXT])
                table.loc[index, FUNCTION_BLOCK_TYPE] = str(function_block_type)

                db = replace_texts(db_template,
                                   {FUNCTION_TEXT: str(row[FUNCTION_TEXT]),
                                    INPUT_PLC_TAG_NAME: str(row[INPUT_PLC_TAG_NAME]),
                                    OUTPUT_PLC_TAG_NAME: str(row[OUTPUT_PLC_TAG_NAME]),
                                    FUNCTION_BLOCK_TYPE: function_block_type}
                                   )

                table.loc[index, SOFTWARE_CONFIGURATION_REQUIRED] = bool(matched_rows[SOFTWARE_CONFIGURATION_REQUIRED].iloc[0] == True)

            elif match_mask_eplan_type_identifier.any():
                matched_rows = softwareMap_df[match_mask_eplan_type_identifier]
                function_block_type = matched_rows[FUNCTION_BLOCK_TYPE].iloc[0]

                table.loc[index, DATA_BLOCK_NAME] = str(row[FUNCTION_TEXT])
                table.loc[index, FUNCTION_BLOCK_TYPE] = str(function_block_type)

                db = replace_texts(db_template,
                                   {FUNCTION_TEXT: str(row[FUNCTION_TEXT]),
                                    INPUT_PLC_TAG_NAME: str(row[INPUT_PLC_TAG_NAME]),
                                    OUTPUT_PLC_TAG_NAME: str(row[OUTPUT_PLC_TAG_NAME]),
                                    FUNCTION_BLOCK_TYPE: function_block_type}
                                   )

                table.loc[index, SOFTWARE_CONFIGURATION_REQUIRED] = bool(matched_rows[SOFTWARE_CONFIGURATION_REQUIRED].iloc[0] == True)

            elif match_mask_data_type.any():
                matched_rows = softwareMap_df[match_mask_data_type]
                function_block_type = matched_rows[FUNCTION_BLOCK_TYPE].iloc[0]

                table.loc[index, DATA_BLOCK_NAME] = str(row[FUNCTION_TEXT])
                table.loc[index, FUNCTION_BLOCK_TYPE] = str(function_block_type)

                db = replace_texts(db_template,
                                   {FUNCTION_TEXT: str(row[FUNCTION_TEXT]),
                                    INPUT_PLC_TAG_NAME: str(row[INPUT_PLC_TAG_NAME]),
                                    OUTPUT_PLC_TAG_NAME: str(row[OUTPUT_PLC_TAG_NAME]),
                                    FUNCTION_BLOCK_TYPE: function_block_type}
                                   )

                table.loc[index, SOFTWARE_CONFIGURATION_REQUIRED] = bool(matched_rows[SOFTWARE_CONFIGURATION_REQUIRED].iloc[0] == True)

            else:
                # report which rows have PLC tags and function text but failed to generate software
                table.loc[index, SOFTWARE_GENERATION_FAILED] = True
                ob_idb_call = '// ' + SOFTWARE_GENERATION_FAILED + ': ' + row[FULL_DEVICE_TAG] + ' ' + row[PLC_TAG_COMMENT]
                function_block_type = np.nan

            idbs = idbs + db + '\n\n'

            if table.loc[index, SOFTWARE_CONFIGURATION_REQUIRED]:
                ob_idb_call = ob_idb_call + ' // ' + SOFTWARE_CONFIGURATION_REQUIRED + ': ' + str(table.loc[index, END_DEVICE_PART_NUMBER])

            if table.loc[index, HARDWARE_CONFIGURATION_REQUIRED]:
                ob_idb_call = ob_idb_call + ' // ' + HARDWARE_CONFIGURATION_REQUIRED + ': ' + str(table.loc[index, EPLAN_TYPE_IDENTIFIER])

            if station_id != row[STATION_ID]:
                ob_idb_call = '\n' + '// STATION: ' + str(row[STATION_ID]) + '\n' + ob_idb_call

            ob_idb_calls = ob_idb_calls + ob_idb_call + '\n'
            station_id = row[STATION_ID]

    # for each CPU make a new scl file
    sclFile = ob_template.replace(INSTANCE_DATA_BLOCK_CALLS, ob_idb_calls)
    sclFile = sclFile + '\n' + idbs
    open(output_path + cpu_name + '.scl', 'w', encoding='utf-8').write(sclFile)

# endregion

# ------------------------------------------------------------------------------------------------------------------------------------
# region Generated Table Output
table.to_csv(GENERATED_TABLE, index=False)

ioCheckOutTable = table.dropna(subset=[IO_CHECK_OUT])
ioCheckOutTable = ioCheckOutTable[[IO_CHECK_OUT,CPU_NAME,STATION_ID,PART_NUMBER,END_DEVICE_FULL_DEVICE_TAG,
                         END_DEVICE_PART_NUMBER, CONVERTER_PART_NUMBER, INPUT_PLC_TAG_NAME, OUTPUT_PLC_TAG_NAME, DATA_BLOCK_NAME]]

ioCheckOutTable.to_csv(GENERATED_IO_CHECK_OUT_TABLE, index=False)
# endregion