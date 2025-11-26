# Description:
# This function takes eplan export data, a hardware map, and .xml templates as inputs
# The script produces a .aml file that can be imported into TIA portal. The way this is
# accomplished is mainly by replacing string placeholders in the xml templates from information
# mapped to the eplan export data. 
# A table is also created that tells you which modules require further manual configuration.

import pandas as pd
import uuid
import xml.dom.minidom
import re
import xml.sax.saxutils
import tabulate
import math

# region String Constants
# anything inside {{}} corresponds to replacement text inside a template

# Table details: eplan export name and column names
EPLAN_EXPORT_XLSX = 'eplan_export_3.xlsx'
STATION_ID = '{{STATION ID}}'
FULL_DEVICE_TAG = '{{FULL DEVICE TAG}}'
CPU_NAME = 'cpu name'
SLOT_NUMBER = '{{SLOT NUMBER}}'
CHANNEL = 'channel'
PLC_TAG_COMMENT = '{{PLC TAG COMMENT}}'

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

# Table details: column names that need to be added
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

# Non export specific xml formated templates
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
GENERATED_TABLE = 'output/generated_table.csv'
GENERATED_PROJECT = 'output/generated_project.aml'

# endregion

# region Export Mapping
# Map rows of hardware map to the eplan export
# Furth columns will be appended later in the script
eplan_df = pd.read_excel(EPLAN_EXPORT_XLSX)
hardware_map_df = pd.read_excel(HARDWARE_MAP_XLSX)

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

result = pd.concat([part_match_df, matched_by_type]).sort_index()
# indicate which rows didn't have a match and which ones need manual configuration later on
result['part number missing'] = result['_merge'] != "both"
result['requires manual configuration'] = ~result[EPLAN_TYPE_IDENTIFIER].isin(hardware_map_df[EPLAN_TYPE_IDENTIFIER])
result = result.drop(columns='_merge')
result[INPUT_ADDRESS_LENGTH] = result[INPUT_ADDRESS_LENGTH].astype('Int64')
result[OUTPUT_ADDRESS_LENGTH] = result[OUTPUT_ADDRESS_LENGTH].astype('Int64')


# uncomment to see result before doing more processing
# print(tabulate.tabulate(result, headers="keys", tablefmt="psql"))

# endregion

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
    l = str()
    for length, data_types in prefix_group_map.items():
        if datatype in data_types:
            l = length
        else:
            l = None

    if datatype == 'Bool':
        if channel < 8:
            return float(str(int(start_address)) + '.' + str(int(channel)))
        else:
            return float(str(int(start_address) + 1) + '.' + str(int(channel)))
    elif l != None:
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

# region Build AML file

# start with a blank project
project_devices = str()
project_subnets = str()
project_links = str()
linkNumber = 1
subnetNumber = 1

# for each CPU
for index, row in result[result[CPU_NAME].isna()].iterrows():
    # blank tag table
    plc_tag_tables = str()

    # links
    result.loc[index, SUBNET_NUMBER] = subnetNumber
    subnetNumber += 1
    result.loc[index, SUBNET_UUID] = str(uuid.uuid4())

    result.loc[index, NODE_LINK_NUMBER] = linkNumber
    linkNumber += 1
    result.loc[index, NODE_UUID] = str(uuid.uuid4())

    result.loc[index, INTERFACE_LINK_NUMBER] = linkNumber
    linkNumber += 1
    result.loc[index, IO_SYSTEM_UUID] = str(uuid.uuid4())

    # cpu
    cpu_template = open(userTemplatePath + result.loc[index, TEMPLATE], 'r', encoding='utf-8').read()
    cpu = replace_texts(cpu_template, {
        FULL_DEVICE_TAG: result.loc[index, FULL_DEVICE_TAG],
        STATION_ID: result.loc[index, STATION_ID],
        NODE_UUID: result.loc[index, NODE_UUID],
        IO_SYSTEM_UUID: result.loc[index, IO_SYSTEM_UUID],
        TYPE_IDENTIFIER: result.loc[index, TYPE_IDENTIFIER],
        TYPE_IDENTIFIER_1: str(result.loc[index, TYPE_IDENTIFIER_1])
    })

    # cpu memory allocation
    inputAddress = int(0)
    outputAddress = int(0)

    # address
    address = str()

    # plc tags
    plcTag_inputs = str()
    plcTag_outputs = str()

    if TEMPLATE_SLOT_MODULES in cpu:
        # for cpus that have modules, get their modules
        module_rows = result[(result[CPU_NAME] == row[FULL_DEVICE_TAG]) & (result[STATION_ID] == row[FULL_DEVICE_TAG])].groupby(SLOT_NUMBER)
        group_index = module_rows.cumcount()

        modules = str()
        address = str()
        # for each module that needs to be slotted in, build up the module
        for module_id, module_group_df in module_rows:
            for module_index, module_row in module_group_df.iterrows():

                # each module needs address info
                if 0 == group_index.loc[module_index]:

                    if not pd.isna(module_row[INPUT_ADDRESS_LENGTH]) and not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                        result.loc[module_index, INPUT_ADDRESS] = str(int(inputAddress))
                        inputAddress += get_address(module_row[INPUT_ADDRESS_LENGTH])
                        result.loc[module_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                        outputAddress += get_address(module_row[OUTPUT_ADDRESS_LENGTH])

                        address = replace_texts(address_inputOutput_template, {
                            INPUT_ADDRESS: str(result.loc[module_index, INPUT_ADDRESS]),
                            INPUT_ADDRESS_LENGTH: str(result.loc[module_index, INPUT_ADDRESS_LENGTH]),
                            OUTPUT_ADDRESS: str(result.loc[module_index, OUTPUT_ADDRESS]),
                            OUTPUT_ADDRESS_LENGTH: str(result.loc[module_index, OUTPUT_ADDRESS_LENGTH])
                        })

                    elif not pd.isna(module_row[INPUT_ADDRESS_LENGTH]):
                        result.loc[module_index, INPUT_ADDRESS] = str(int(inputAddress))
                        inputAddress += get_address(module_row[INPUT_ADDRESS_LENGTH])

                        address = replace_texts(address_input_template, {
                            INPUT_ADDRESS: str(result.loc[module_index, INPUT_ADDRESS]),
                            INPUT_ADDRESS_LENGTH: str(result.loc[module_index, INPUT_ADDRESS_LENGTH])
                        })

                    elif not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                        result.loc[module_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                        outputAddress += get_address(module_row[OUTPUT_ADDRESS_LENGTH])

                        # pick back up here and use the replacement texts function, then see about replacing the address/plc tag sections with a function (potential reduction 200->50)
                        address = replace_texts(address_output_template, {
                            OUTPUT_ADDRESS: str(result.loc[module_index, OUTPUT_ADDRESS]),
                            OUTPUT_ADDRESS_LENGTH: str(result.loc[module_index, OUTPUT_ADDRESS_LENGTH])
                        })

                    module_template = open(userTemplatePath + result.loc[module_index, TEMPLATE], 'r', encoding='utf-8').read()

                    module = replace_texts(module_template, {
                        FULL_DEVICE_TAG: result.loc[module_index, FULL_DEVICE_TAG],
                        TYPE_IDENTIFIER: result.loc[module_index, TYPE_IDENTIFIER],
                        SLOT_NUMBER: str(int(result.loc[module_index, SLOT_NUMBER])),
                        TEMPLATE_SLOT_ADDRESS: address
                    })

                    modules = modules + module

                # every row needs unique plc tags
                plctag_input = float()
                plctag_output = float()
                if not pd.isna(module_row[INPUT_ADDRESS_LENGTH]):
                    plctag_input = get_next_plctag_address(group_index.loc[module_index], result.loc[module_index, INPUT_PLC_TAG_DATA_TYPE], result.loc[module_group_df.iloc[0].name, INPUT_ADDRESS])
                    result.loc[module_index, INPUT_PLC_TAG_ADDRESS] = format_address(result.loc[module_index, INPUT_PLC_TAG_DATA_TYPE], plctag_input)
                    result.loc[module_index, INPUT_PLC_TAG_NAME] = module_row[FULL_DEVICE_TAG] + channel_to_string(module_row[CHANNEL]) + '_IN'

                    plcTag_inputs = plcTag_inputs + replace_texts(plcTag_input_template, {
                        INPUT_PLC_TAG_ADDRESS: result.loc[module_index, INPUT_PLC_TAG_ADDRESS],
                        INPUT_PLC_TAG_NAME: result.loc[module_index, INPUT_PLC_TAG_NAME],
                        INPUT_PLC_TAG_DATA_TYPE: str(result.loc[module_index, INPUT_PLC_TAG_DATA_TYPE]),
                        PLC_TAG_COMMENT: xml.sax.saxutils.escape(str(result.loc[module_index, PLC_TAG_COMMENT]))
                    })

                if not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                    plctag_output = get_next_plctag_address(group_index.loc[module_index], result.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE], result.loc[module_group_df.iloc[0].name, OUTPUT_ADDRESS])
                    result.loc[module_index, OUTPUT_PLC_TAG_ADDRESS] = format_address(result.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE], plctag_output)
                    result.loc[module_index, OUTPUT_PLC_TAG_NAME] = module_row[FULL_DEVICE_TAG] + channel_to_string(module_row[CHANNEL]) + '_OUT'

                    plcTag_outputs = plcTag_outputs + replace_texts(plcTag_output_template, {
                        OUTPUT_PLC_TAG_ADDRESS: result.loc[module_index, OUTPUT_PLC_TAG_ADDRESS],
                        OUTPUT_PLC_TAG_NAME: result.loc[module_index, OUTPUT_PLC_TAG_NAME],
                        OUTPUT_PLC_TAG_DATA_TYPE: str(result.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE]),
                        PLC_TAG_COMMENT: xml.sax.saxutils.escape(str(result.loc[module_index, PLC_TAG_COMMENT]))
                    })

        # modules
        cpu = cpu.replace(TEMPLATE_SLOT_MODULES, modules)
        # plc tags
        plc_tag_table = plc_tag_table_template
        plc_tag_table = plc_tag_table.replace(STATION_ID, result.loc[index, STATION_ID])
        plc_tag_table = plc_tag_table.replace(TEMPLATE_SLOT_PLC_TAGS, plcTag_inputs + plcTag_outputs)
        plc_tag_tables = plc_tag_tables + plc_tag_table

    # get stations that belong to CPU but not any modules that belong to the cpu itself
    stations = result[(result[CPU_NAME] == row[FULL_DEVICE_TAG]) & (result[STATION_ID] != row[FULL_DEVICE_TAG])].groupby(STATION_ID)

    # for each station
    for station_id, station_group_df in stations:
        # interface and subnet links
        first_row_index = station_group_df.iloc[0].name
        first_row_value = station_group_df.iloc[0]

        result.loc[first_row_index, NODE_LINK_NUMBER] = linkNumber
        linkNumber += 1
        result.loc[first_row_index, NODE_UUID] = str(uuid.uuid4())
        result.loc[first_row_index, SUBNET_UUID] = result.at[index, SUBNET_UUID]

        result.loc[first_row_index, INTERFACE_LINK_NUMBER] = linkNumber
        linkNumber += 1
        result.loc[first_row_index, INTERFACE_UUID] = str(uuid.uuid4())
        result.loc[first_row_index, IO_SYSTEM_UUID] = result.at[index, IO_SYSTEM_UUID]

        # build station
        station_template = open(userTemplatePath + result.loc[first_row_index, TEMPLATE], 'r', encoding='utf-8').read()
        station = replace_texts(station_template, {
            FULL_DEVICE_TAG: result.loc[first_row_index, FULL_DEVICE_TAG],
            STATION_ID: result.loc[first_row_index, STATION_ID],
            INTERFACE_UUID: str(result.loc[first_row_index, INTERFACE_UUID]),
            NODE_UUID: result.loc[first_row_index, NODE_UUID],
            TYPE_IDENTIFIER: str(result.loc[first_row_index, TYPE_IDENTIFIER])
        })

        # address
        address = str()
        # plc tags
        plcTag_inputs = str()
        plcTag_outputs = str()

        if not pd.isna(first_row_value[INPUT_ADDRESS_LENGTH]) and not pd.isna(first_row_value[OUTPUT_ADDRESS_LENGTH]):
            result.loc[first_row_index, INPUT_ADDRESS] = str(int(inputAddress))
            inputAddress += get_address(first_row_value[INPUT_ADDRESS_LENGTH])
            result.loc[first_row_index, OUTPUT_ADDRESS] = str(int(outputAddress))
            outputAddress += get_address(first_row_value[OUTPUT_ADDRESS_LENGTH])

            address = replace_texts(address_inputOutput_template, {
                INPUT_ADDRESS: str(result.loc[first_row_index, INPUT_ADDRESS]),
                INPUT_ADDRESS_LENGTH: str(result.loc[first_row_index, INPUT_ADDRESS_LENGTH]),
                OUTPUT_ADDRESS: str(result.loc[first_row_index, OUTPUT_ADDRESS]),
                OUTPUT_ADDRESS_LENGTH: str(result.loc[first_row_index, OUTPUT_ADDRESS_LENGTH])
            })
            station = station.replace(TEMPLATE_SLOT_ADDRESS, address)
        elif not pd.isna(first_row_value[INPUT_ADDRESS_LENGTH]):
            result.loc[first_row_index, INPUT_ADDRESS] = str(int(inputAddress))
            inputAddress += get_address(first_row_value[INPUT_ADDRESS_LENGTH])

            address = replace_texts(address_input_template, {
                INPUT_ADDRESS: str(result.loc[first_row_index, INPUT_ADDRESS]),
                INPUT_ADDRESS_LENGTH: str(result.loc[first_row_index, INPUT_ADDRESS_LENGTH])
            })
            station = station.replace(TEMPLATE_SLOT_ADDRESS, address)
        elif not pd.isna(first_row_value[OUTPUT_ADDRESS_LENGTH]):
            result.loc[first_row_index, OUTPUT_ADDRESS] = str(int(outputAddress))
            outputAddress += get_address(first_row_value[OUTPUT_ADDRESS_LENGTH])

            address = replace_texts(address_output_template, {
                OUTPUT_ADDRESS: str(result.loc[first_row_index, OUTPUT_ADDRESS]),
                OUTPUT_ADDRESS_LENGTH: str(result.loc[first_row_index, OUTPUT_ADDRESS_LENGTH])
            })
            station = station.replace(TEMPLATE_SLOT_ADDRESS, address)

        # stations that are defined by a single row
        if not pd.isna(first_row_value[INPUT_ADDRESS_LENGTH]):
            result.loc[first_row_index, INPUT_PLC_TAG_ADDRESS] = format_address(result.loc[first_row_index, INPUT_PLC_TAG_DATA_TYPE], result.loc[first_row_index, INPUT_ADDRESS])
            result.loc[first_row_index, INPUT_PLC_TAG_NAME] = first_row_value[FULL_DEVICE_TAG] + channel_to_string(first_row_value[CHANNEL]) + '_IN'

            plcTag_inputs = plcTag_inputs + replace_texts(plcTag_input_template, {
                INPUT_PLC_TAG_ADDRESS: str(result.loc[first_row_index, INPUT_PLC_TAG_ADDRESS]),
                INPUT_PLC_TAG_NAME: result.loc[first_row_index, INPUT_PLC_TAG_NAME],
                INPUT_PLC_TAG_DATA_TYPE: str(result.loc[first_row_index, INPUT_PLC_TAG_DATA_TYPE]),
                PLC_TAG_COMMENT: xml.sax.saxutils.escape(str(result.loc[first_row_index, PLC_TAG_COMMENT]))
            })
        if not pd.isna(first_row_value[OUTPUT_ADDRESS_LENGTH]):
            result.loc[first_row_index, OUTPUT_PLC_TAG_ADDRESS] = format_address(result.loc[first_row_index, OUTPUT_PLC_TAG_DATA_TYPE], result.loc[first_row_index, OUTPUT_ADDRESS])
            result.loc[first_row_index, OUTPUT_PLC_TAG_NAME] = first_row_value[FULL_DEVICE_TAG] + channel_to_string(first_row_value[CHANNEL]) + '_OUT'

            plcTag_outputs = plcTag_outputs + replace_texts(plcTag_output_template, {
                OUTPUT_PLC_TAG_ADDRESS: str(result.loc[first_row_index, OUTPUT_PLC_TAG_ADDRESS]),
                OUTPUT_PLC_TAG_NAME: result.loc[first_row_index, OUTPUT_PLC_TAG_NAME],
                OUTPUT_PLC_TAG_DATA_TYPE: str(result.loc[first_row_index, OUTPUT_PLC_TAG_DATA_TYPE]),
                PLC_TAG_COMMENT: xml.sax.saxutils.escape(str(result.loc[first_row_index, PLC_TAG_COMMENT]))
            })

        if not pd.isna(first_row_value[TYPE_IDENTIFIER_1]):
            station = station.replace(TYPE_IDENTIFIER_1, str(result.loc[first_row_index, TYPE_IDENTIFIER_1]))

        if TEMPLATE_SLOT_MODULES in station:

            # get rows modules that belong to station that has modules
            module_rows = station_group_df.iloc[1:].groupby(SLOT_NUMBER)
            group_index = module_rows.cumcount()

            modules = str()
            address = str()
            # for each module that needs to be slotted in, build up the module
            for module_id, module_group_df in module_rows:
                for module_index, module_row in module_group_df.iterrows():
                    if 0 == group_index.loc[module_index]:

                        if not pd.isna(module_row[INPUT_ADDRESS_LENGTH]) and not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                            result.loc[module_index, INPUT_ADDRESS] = str(int(inputAddress))
                            inputAddress += get_address(module_row[INPUT_ADDRESS_LENGTH])
                            result.loc[module_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                            outputAddress += get_address(module_row[OUTPUT_ADDRESS_LENGTH])

                            address = address_inputOutput_template.replace(INPUT_ADDRESS, str(result.loc[module_index, INPUT_ADDRESS]))
                            address = address.replace(INPUT_ADDRESS_LENGTH, str(result.loc[module_index, INPUT_ADDRESS_LENGTH]))
                            address = address.replace(OUTPUT_ADDRESS, str(result.loc[module_index, OUTPUT_ADDRESS]))
                            address = address.replace(OUTPUT_ADDRESS_LENGTH, str(result.loc[module_index, OUTPUT_ADDRESS_LENGTH]))

                        elif not pd.isna(module_row[INPUT_ADDRESS_LENGTH]):
                            result.loc[module_index, INPUT_ADDRESS] = str(int(inputAddress))
                            inputAddress += get_address(module_row[INPUT_ADDRESS_LENGTH])

                            address = address_input_template.replace(INPUT_ADDRESS, str(result.loc[module_index, INPUT_ADDRESS]))
                            address = address.replace(INPUT_ADDRESS_LENGTH, str(result.loc[module_index, INPUT_ADDRESS_LENGTH]))


                        elif not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                            result.loc[module_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                            outputAddress += get_address(module_row[OUTPUT_ADDRESS_LENGTH])

                            address = address_output_template.replace(OUTPUT_ADDRESS, str(result.loc[module_index, OUTPUT_ADDRESS]))
                            address = address.replace(OUTPUT_ADDRESS_LENGTH, str(int(result.loc[module_index, OUTPUT_ADDRESS_LENGTH])))

                        module_template = open(userTemplatePath + result.loc[module_index, TEMPLATE], 'r', encoding='utf-8').read()
                        module = module_template.replace(FULL_DEVICE_TAG, result.loc[module_index, FULL_DEVICE_TAG])
                        module = module.replace(TYPE_IDENTIFIER, result.loc[module_index, TYPE_IDENTIFIER])
                        module = module.replace(SLOT_NUMBER, str(int(result.loc[module_index, SLOT_NUMBER])))
                        module = module.replace(TEMPLATE_SLOT_ADDRESS, address)
                        modules = modules + module

                    # every row needs unique plc tags
                    plctag_input = float()
                    plctag_output = float()
                    if not pd.isna(module_row[INPUT_ADDRESS_LENGTH]):
                        plctag_input = get_next_plctag_address(group_index.loc[module_index], result.loc[module_index, INPUT_PLC_TAG_DATA_TYPE], result.loc[module_group_df.iloc[0].name, INPUT_ADDRESS])
                        result.loc[module_index, INPUT_PLC_TAG_ADDRESS] = format_address(result.loc[module_index, INPUT_PLC_TAG_DATA_TYPE], plctag_input)
                        result.loc[module_index, INPUT_PLC_TAG_NAME] = module_row[FULL_DEVICE_TAG] + channel_to_string(module_row[CHANNEL]) + '_IN'

                        plcTag_inputs = plcTag_inputs + plcTag_input_template.replace(INPUT_PLC_TAG_ADDRESS, result.loc[module_index, INPUT_PLC_TAG_ADDRESS])
                        plcTag_inputs = plcTag_inputs.replace(INPUT_PLC_TAG_NAME, result.loc[module_index, INPUT_PLC_TAG_NAME])
                        plcTag_inputs = plcTag_inputs.replace(INPUT_PLC_TAG_DATA_TYPE, str(result.loc[module_index, INPUT_PLC_TAG_DATA_TYPE]))
                        plcTag_inputs = plcTag_inputs.replace(PLC_TAG_COMMENT, xml.sax.saxutils.escape(str(result.loc[module_index, PLC_TAG_COMMENT])))

                    if not pd.isna(module_row[OUTPUT_ADDRESS_LENGTH]):
                        plctag_output = get_next_plctag_address(group_index.loc[module_index], result.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE], result.loc[module_group_df.iloc[0].name, OUTPUT_ADDRESS])
                        result.loc[module_index, OUTPUT_PLC_TAG_ADDRESS] = format_address(result.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE], plctag_output)
                        result.loc[module_index, OUTPUT_PLC_TAG_NAME] = module_row[FULL_DEVICE_TAG] + channel_to_string(module_row[CHANNEL]) + '_OUT'

                        result.loc[module_index, OUTPUT_PLC_TAG_NAME] = module_row[FULL_DEVICE_TAG] + channel_to_string(module_row[CHANNEL]) + '_OUT'
                        plcTag_outputs = plcTag_outputs + plcTag_output_template.replace(OUTPUT_PLC_TAG_ADDRESS, str(result.loc[module_index, OUTPUT_PLC_TAG_ADDRESS]))
                        plcTag_outputs = plcTag_outputs.replace(OUTPUT_PLC_TAG_NAME, result.loc[module_index, OUTPUT_PLC_TAG_NAME])
                        plcTag_outputs = plcTag_outputs.replace(OUTPUT_PLC_TAG_DATA_TYPE, result.loc[module_index, OUTPUT_PLC_TAG_DATA_TYPE])
                        plcTag_outputs = plcTag_outputs.replace(PLC_TAG_COMMENT, xml.sax.saxutils.escape(result.loc[module_index, PLC_TAG_COMMENT]))

            # modules
            station = station.replace(TEMPLATE_SLOT_MODULES, modules)

        # for each module that doesn't need to be slotted in
        else:
            for subsequent_index, subsequent_row in station_group_df.iloc[1:].iterrows():
                address = str()
                if not pd.isna(subsequent_row[INPUT_ADDRESS_LENGTH]) and not pd.isna(subsequent_row[OUTPUT_ADDRESS_LENGTH]):
                    result.loc[subsequent_index, INPUT_ADDRESS] = str(int(inputAddress))
                    inputAddress += get_address(subsequent_row[INPUT_ADDRESS_LENGTH])
                    result.loc[subsequent_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                    outputAddress += get_address(subsequent_row[OUTPUT_ADDRESS_LENGTH])

                    address = address_inputOutput_template.replace(INPUT_ADDRESS, result.loc[subsequent_index, INPUT_ADDRESS])
                    address = address.replace(INPUT_ADDRESS_LENGTH, str(int(result.loc[subsequent_index, INPUT_ADDRESS_LENGTH])))
                    address = address.replace(OUTPUT_ADDRESS, result.loc[subsequent_index, OUTPUT_ADDRESS])
                    address = address.replace(OUTPUT_ADDRESS_LENGTH, str(int(result.loc[subsequent_index, OUTPUT_ADDRESS_LENGTH])))

                elif not pd.isna(subsequent_row[INPUT_ADDRESS_LENGTH]):
                    result.loc[subsequent_index, INPUT_ADDRESS] = str(int(inputAddress))
                    inputAddress += get_address(subsequent_row[INPUT_ADDRESS_LENGTH])

                    address = address_input_template.replace(INPUT_ADDRESS, result.loc[subsequent_index, INPUT_ADDRESS])
                    address = address.replace(INPUT_ADDRESS_LENGTH, str(int(result.loc[subsequent_index, INPUT_ADDRESS_LENGTH])))

                elif not pd.isna(subsequent_row[OUTPUT_ADDRESS_LENGTH]):
                    result.loc[subsequent_index, OUTPUT_ADDRESS] = str(int(outputAddress))
                    outputAddress += get_address(subsequent_row[OUTPUT_ADDRESS_LENGTH])

                    address = address_output_template.replace(OUTPUT_ADDRESS, result.loc[subsequent_index, OUTPUT_ADDRESS])
                    address = address.replace(OUTPUT_ADDRESS_LENGTH, str(int(result.loc[subsequent_index, OUTPUT_ADDRESS_LENGTH])))

                if not pd.isna(subsequent_row[INPUT_ADDRESS_LENGTH]):
                    result.loc[subsequent_index, INPUT_PLC_TAG_ADDRESS] = format_address(result.loc[subsequent_index, INPUT_PLC_TAG_DATA_TYPE], result.loc[subsequent_index, INPUT_ADDRESS])
                    result.loc[subsequent_index, INPUT_PLC_TAG_NAME] = subsequent_row[FULL_DEVICE_TAG] + channel_to_string(subsequent_row[CHANNEL]) + '_IN'

                    plcTag_inputs = plcTag_inputs + plcTag_input_template.replace(INPUT_PLC_TAG_ADDRESS, result.loc[subsequent_index, INPUT_PLC_TAG_ADDRESS])
                    plcTag_inputs = plcTag_inputs.replace(INPUT_PLC_TAG_NAME, result.loc[subsequent_index, INPUT_PLC_TAG_NAME])
                    plcTag_inputs = plcTag_inputs.replace(INPUT_PLC_TAG_DATA_TYPE, result.loc[subsequent_index, INPUT_PLC_TAG_DATA_TYPE])
                    plcTag_inputs = plcTag_inputs.replace(PLC_TAG_COMMENT, xml.sax.saxutils.escape(result.loc[subsequent_index, PLC_TAG_COMMENT]))

                if not pd.isna(subsequent_row[OUTPUT_ADDRESS_LENGTH]):
                    result.loc[subsequent_index, OUTPUT_PLC_TAG_ADDRESS] = format_address(result.loc[subsequent_index, OUTPUT_PLC_TAG_DATA_TYPE], result.loc[subsequent_index, OUTPUT_ADDRESS])
                    result.loc[subsequent_index, OUTPUT_PLC_TAG_NAME] = subsequent_row[FULL_DEVICE_TAG] + channel_to_string(subsequent_row[CHANNEL]) + '_OUT'

                    plcTag_outputs = plcTag_outputs + plcTag_output_template.replace(OUTPUT_PLC_TAG_ADDRESS, result.loc[subsequent_index, OUTPUT_PLC_TAG_ADDRESS])
                    plcTag_outputs = plcTag_outputs.replace(OUTPUT_PLC_TAG_NAME, result.loc[subsequent_index, OUTPUT_PLC_TAG_NAME])
                    plcTag_outputs = plcTag_outputs.replace(OUTPUT_PLC_TAG_DATA_TYPE, result.loc[subsequent_index, OUTPUT_PLC_TAG_DATA_TYPE])
                    plcTag_outputs = plcTag_outputs.replace(PLC_TAG_COMMENT, xml.sax.saxutils.escape(result.loc[subsequent_index, PLC_TAG_COMMENT]))

                # continue build station
                station = station.replace(TEMPLATE_SLOT_ADDRESS, address, 1)

                station = station.replace(TYPE_IDENTIFIER_1, str(result.loc[subsequent_index, TYPE_IDENTIFIER_1]), 1)

        # plc tags
        plc_tag_table = plc_tag_table_template
        plc_tag_table = plc_tag_table.replace(STATION_ID, result.loc[first_row_index, STATION_ID])
        plc_tag_table = plc_tag_table.replace(TEMPLATE_SLOT_PLC_TAGS, plcTag_inputs + plcTag_outputs)
        plc_tag_tables = plc_tag_tables + plc_tag_table
        # add stations (devices) together
        project_devices = station + project_devices

        # links
        project_link_interfaceToIoSystem = project_link_interfaceToIoSystem_template.replace(INTERFACE_LINK_NUMBER, str(result.loc[first_row_index, INTERFACE_LINK_NUMBER]))
        project_link_interfaceToIoSystem = project_link_interfaceToIoSystem.replace(INTERFACE_UUID, result.loc[first_row_index, INTERFACE_UUID])
        project_link_interfaceToIoSystem = project_link_interfaceToIoSystem.replace(IO_SYSTEM_UUID, str(result.loc[first_row_index, IO_SYSTEM_UUID]))
        project_link_nodeToSubnet = project_link_nodeToSubnet_template.replace(NODE_LINK_NUMBER, str(result.loc[first_row_index, NODE_LINK_NUMBER]))
        project_link_nodeToSubnet = project_link_nodeToSubnet.replace(NODE_UUID, result.loc[first_row_index, NODE_UUID])
        project_link_nodeToSubnet = project_link_nodeToSubnet.replace(SUBNET_UUID, str(result.loc[first_row_index, SUBNET_UUID]))
        project_links = project_link_nodeToSubnet + project_link_interfaceToIoSystem + project_links

    # subnet
    project_subnet = project_subnet_template.replace(SUBNET_UUID, result.loc[index, SUBNET_UUID])
    project_subnet = project_subnet.replace(SUBNET_NUMBER, str(subnetNumber))
    project_subnets = project_subnets + project_subnet

    # cpu
    cpu = cpu.replace(TEMPLATE_SLOT_PLC_TAG_TABLES, plc_tag_tables)
    project_devices = cpu + project_devices

    # links
    project_link_nodeToSubnet = project_link_nodeToSubnet_template.replace(NODE_LINK_NUMBER, str(result.loc[index, NODE_LINK_NUMBER]))
    project_link_nodeToSubnet = project_link_nodeToSubnet.replace(NODE_UUID, result.loc[index, NODE_UUID])
    project_link_nodeToSubnet = project_link_nodeToSubnet.replace(SUBNET_UUID, result.loc[index, SUBNET_UUID])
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
result.to_csv(GENERATED_TABLE, index=False)

# print the project and save the file, format it pretty first
dom = xml.dom.minidom.parseString(project)
pretty_xml = dom.toprettyxml(indent="  ")
cleaned_xml = re.sub(r'^\s*$\n', '', pretty_xml, flags=re.MULTILINE)
cleaned_xml = cleaned_xml.replace('\ufeff', '')
# print(cleaned_xml)
open(GENERATED_PROJECT, 'w', encoding='utf-8').write(cleaned_xml)
# endregion
