from enum import nonmember
import pandas as pd
import uuid
import xml.dom.minidom
import re
import xml.sax.saxutils
import tabulate
import math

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
            return float(str(int(start_address)) + '.' + str(channel))
        else:
            return float(str(int(start_address) + 1) + '.' + str(channel))
    elif l != None:
        return int(int(start_address) + channel * int(l) / 8)
    else:
        return start_address


# Map rows of hardware map to the eplan export for later usage
eplan_df = pd.read_excel("eplan_export.xlsx")
hardware_map_df = pd.read_excel("hardware_map.xlsx")

hardware_map_df_dropparts = hardware_map_df.drop(columns="part number")
type_match_df = eplan_df.merge(
    hardware_map_df_dropparts.dropna(subset=['eplan type identifier']),
    on="eplan type identifier",
    how='left',
    indicator=True
)
matched_by_type = type_match_df[type_match_df['_merge'] == 'both']

unmatched_from_export = eplan_df.loc[type_match_df[type_match_df['_merge'] == 'left_only'].index]
part_match_df = unmatched_from_export.merge(
    hardware_map_df.drop(columns=['eplan type identifier']),
    on="part number",
    how='left',
    indicator=True
).set_index(unmatched_from_export.index)

result = pd.concat([part_match_df, matched_by_type]).sort_index()
# indicate which rows didn't have a match and which ones need manual configuration later on
result['part number missing'] = result['_merge'] != "both"
result['requires manual configuration'] = ~result['eplan type identifier'].isin(hardware_map_df['eplan type identifier'])
result = result.drop(columns='_merge')
result['{{INPUT ADDRESS LENGTH}}'] = result['{{INPUT ADDRESS LENGTH}}'].astype('Int64')
result['{{OUTPUT ADDRESS LENGTH}}'] = result['{{OUTPUT ADDRESS LENGTH}}'].astype('Int64')


# print(tabulate.tabulate(result, headers="keys", tablefmt="psql"))
# The map has been made and is ready for further processing for addresses and link info etc


def channel_to_string(channel):
    if pd.isna(channel):
        return ""
    else:
        try:
            return '_' + str(int(channel))
        except ValueError:
            return ""


# start with a blank project ready for inserts
project_template = open("project.xml", 'r', encoding='utf-8').read()
project_devices = str()
project_subnets = str()
project_links = str()
project_link_interfaceToIoSystem_template = open("project_link_interfaceToIoSystem.xml", 'r', encoding='utf-8').read()
project_link_nodeToSubnet_template = open("project_link_nodeToSubnet.xml", 'r', encoding='utf-8').read()

# Now it's time to fill out replacement text
linkNumber = 1
subnetNumber = 1
# for each CPU
for index, row in result[result['cpu name'].isna()].iterrows():
    plc_tag_table_template = open("plc_tag_table.xml", 'r', encoding='utf-8').read()
    plc_tag_tables = str()

    # links
    result.loc[index, '{{SUBNET NUMBER}}'] = subnetNumber
    subnetNumber += subnetNumber
    result.loc[index, '{{SUBNET UUID}}'] = str(uuid.uuid4())
    result.loc[index, '{{SUBNET UUID}}'] = str(uuid.uuid4())

    result.loc[index, '{{NODE LINK NUMBER}}'] = linkNumber
    linkNumber += 1
    result.loc[index, '{{NODE UUID}}'] = str(uuid.uuid4())

    result.loc[index, '{{INTERFACE LINK NUMBER}}'] = linkNumber
    linkNumber += 1
    result.loc[index, '{{IO SYSTEM UUID}}'] = str(uuid.uuid4())

    # get stations that belong to CPU
    stations = result[result['cpu name'] == row['full device tag']].groupby('station id')

    # cpu memory allocation
    inputAddress = int(0)
    outputAddress = int(0)
    # for each station
    for station_id, station_group_df in stations:
        # interface and subnet links
        first_row_index = station_group_df.iloc[0].name
        first_row_value = station_group_df.iloc[0]

        result.loc[first_row_index, '{{NODE LINK NUMBER}}'] = linkNumber
        linkNumber += 1
        result.loc[first_row_index, '{{NODE UUID}}'] = str(uuid.uuid4())
        result.loc[first_row_index, '{{SUBNET UUID}}'] = result.at[index, '{{SUBNET UUID}}']

        result.loc[first_row_index, '{{INTERFACE LINK NUMBER}}'] = linkNumber
        linkNumber += 1
        result.loc[first_row_index, '{{INTERFACE UUID}}'] = str(uuid.uuid4())
        result.loc[first_row_index, '{{IO SYSTEM UUID}}'] = result.at[index, '{{IO SYSTEM UUID}}']

        # build station
        station_template = open(result.loc[first_row_index, 'template'], 'r', encoding='utf-8').read()
        station = station_template.replace('{{DEVICE DT}}', result.loc[first_row_index, 'full device tag'])
        station = station.replace('{{STATION ID}}', result.loc[first_row_index, 'station id'])
        station = station.replace('{{INTERFACE UUID}}', str(result.loc[first_row_index, '{{INTERFACE UUID}}']))
        station = station.replace('{{NODE UUID}}', result.loc[first_row_index, '{{NODE UUID}}'])
        station = station.replace('{{TYPE IDENTIFIER}}', str(result.loc[first_row_index, '{{TYPE IDENTIFIER}}']))

        # address
        address = str()
        address_inputOutput_template = open("address_inputOutput.xml", 'r', encoding='utf-8').read()
        address_input_template = open("address_input.xml", 'r', encoding='utf-8').read()
        address_output_template = open("address_output.xml", 'r', encoding='utf-8').read()

        if not pd.isna(first_row_value['{{INPUT ADDRESS LENGTH}}']) and not pd.isna(first_row_value['{{OUTPUT ADDRESS LENGTH}}']):
            result.loc[first_row_index, '{{INPUT ADDRESS}}'] = str(int(inputAddress))
            inputAddress += get_address(first_row_value['{{INPUT ADDRESS LENGTH}}'])
            result.loc[first_row_index, '{{OUTPUT ADDRESS}}'] = str(int(outputAddress))
            outputAddress += get_address(first_row_value['{{OUTPUT ADDRESS LENGTH}}'])

            address = address_inputOutput_template.replace('{{INPUT ADDRESS}}', str(result.loc[first_row_index, '{{INPUT ADDRESS}}']))
            address = address.replace('{{INPUT ADDRESS LENGTH}}', str(result.loc[first_row_index, '{{INPUT ADDRESS LENGTH}}']))
            address = address.replace('{{OUTPUT ADDRESS}}', str(result.loc[first_row_index, '{{OUTPUT ADDRESS}}']))
            address = address.replace('{{OUTPUT ADDRESS LENGTH}}', str(result.loc[first_row_index, '{{OUTPUT ADDRESS LENGTH}}']))
            station = station.replace('<!-- @slot:ADDRESS-->', address)
        elif not pd.isna(first_row_value['{{INPUT ADDRESS LENGTH}}']):
            result.loc[first_row_index, '{{INPUT ADDRESS}}'] = str(int(inputAddress))
            inputAddress += get_address(first_row_value['{{INPUT ADDRESS LENGTH}}'])

            address = address_input_template.replace('{{INPUT ADDRESS}}', str(result.loc[first_row_index, '{{INPUT ADDRESS}}']))
            address = address.replace('{{INPUT ADDRESS LENGTH}}', str(result.loc[first_row_index, '{{INPUT ADDRESS LENGTH}}']))
            station = station.replace('<!-- @slot:ADDRESS-->', address)
        elif not pd.isna(first_row_value['{{OUTPUT ADDRESS LENGTH}}']):
            result.loc[first_row_index, '{{OUTPUT ADDRESS}}'] = str(int(outputAddress))
            outputAddress += get_address(first_row_value['{{OUTPUT ADDRESS LENGTH}}'])

            address = address_output_template.replace('{{OUTPUT ADDRESS}}', str(result.loc[first_row_index, '{{OUTPUT ADDRESS}}']))
            address = address.replace('{{OUTPUT ADDRESS LENGTH}}', str(result.loc[first_row_index, '{{OUTPUT ADDRESS LENGTH}}']))
            station = station.replace('<!-- @slot:ADDRESS-->', address)

        # plc tags
        plcTag_inputs = str()
        plcTag_outputs = str()
        plcTag_input_template = open("plcTag_input.xml", 'r', encoding='utf-8').read()
        plcTag_output_template = open("plcTag_output.xml", 'r', encoding='utf-8').read()

        # stations that are defined by a single row
        if not pd.isna(first_row_value['{{INPUT ADDRESS LENGTH}}']):
            result.loc[first_row_index, '{{INPUT PLC TAG ADDRESS}}'] = format_address(result.loc[first_row_index, '{{INPUT PLC TAG DATA TYPE}}'], result.loc[first_row_index, '{{INPUT ADDRESS}}'])
            result.loc[first_row_index, '{{INPUT PLC TAG NAME}}'] = first_row_value['full device tag'] + channel_to_string(first_row_value['channel']) + '_IN'

            plcTag_inputs = plcTag_inputs + plcTag_input_template.replace('{{INPUT PLC TAG ADDRESS}}', str(result.loc[first_row_index, '{{INPUT PLC TAG ADDRESS}}']))
            plcTag_inputs = plcTag_inputs.replace('{{INPUT PLC TAG NAME}}', result.loc[first_row_index, '{{INPUT PLC TAG NAME}}'])
            plcTag_inputs = plcTag_inputs.replace('{{INPUT PLC TAG DATA TYPE}}', result.loc[first_row_index, '{{INPUT PLC TAG DATA TYPE}}'])
            plcTag_inputs = plcTag_inputs.replace('{{PLC TAG COMMENT}}', xml.sax.saxutils.escape(result.loc[first_row_index, 'plc tag comment']))

        if not pd.isna(first_row_value['{{OUTPUT ADDRESS LENGTH}}']):
            result.loc[first_row_index, '{{OUTPUT PLC TAG ADDRESS}}'] = format_address(result.loc[first_row_index, '{{OUTPUT PLC TAG DATA TYPE}}'], result.loc[first_row_index, '{{OUTPUT ADDRESS}}'])
            result.loc[first_row_index, '{{OUTPUT PLC TAG NAME}}'] = first_row_value['full device tag'] + channel_to_string(first_row_value['channel']) + '_OUT'

            plcTag_outputs = plcTag_outputs + plcTag_output_template.replace('{{OUTPUT PLC TAG ADDRESS}}', str(result.loc[first_row_index, '{{OUTPUT PLC TAG ADDRESS}}']))
            plcTag_outputs = plcTag_outputs.replace('{{OUTPUT PLC TAG NAME}}', result.loc[first_row_index, '{{OUTPUT PLC TAG NAME}}'])
            plcTag_outputs = plcTag_outputs.replace('{{OUTPUT PLC TAG DATA TYPE}}', result.loc[first_row_index, '{{OUTPUT PLC TAG DATA TYPE}}'])
            plcTag_outputs = plcTag_outputs.replace('{{PLC TAG COMMENT}}', xml.sax.saxutils.escape(result.loc[first_row_index, 'plc tag comment']))

        if not pd.isna(first_row_value['{{TYPE IDENTIFIER 1}}']):
            station = station.replace('{{TYPE IDENTIFIER 1}}', str(result.loc[first_row_index, '{{TYPE IDENTIFIER 1}}']))

        if '<!-- @slot:MODULES-->' in station:

            # get rows modules that belong to station that has modules
            module_rows = station_group_df.iloc[1:].groupby('slot number')
            group_index = module_rows.cumcount()

            modules = str()
            address = str()
            # for each module that needs to be slotted in, build up the module
            for module_id, module_group_df in module_rows:
                for module_index, module_row in module_group_df.iterrows():
                    if 0 == group_index.loc[module_index]:

                        if not pd.isna(module_row['{{INPUT ADDRESS LENGTH}}']) and not pd.isna(row['{{OUTPUT ADDRESS LENGTH}}']):
                            result.loc[module_index, '{{INPUT ADDRESS}}'] = str(int(inputAddress))
                            inputAddress += get_address(module_row['{{INPUT ADDRESS LENGTH}}'])
                            result.loc[module_index, '{{OUTPUT ADDRESS}}'] = str(int(outputAddress))
                            outputAddress += get_address(module_row['{{OUTPUT ADDRESS LENGTH}}'])

                            address = address_inputOutput_template.replace('{{INPUT ADDRESS}}', str(result.loc[module_index, '{{INPUT ADDRESS}}']))
                            address = address.replace('{{INPUT ADDRESS LENGTH}}', str(result.loc[module_index, '{{INPUT ADDRESS LENGTH}}']))
                            address = address.replace('{{OUTPUT ADDRESS}}', str(result.loc[module_index, '{{OUTPUT ADDRESS}}']))
                            address = address.replace('{{OUTPUT ADDRESS LENGTH}}', str(result.loc[module_index, '{{OUTPUT ADDRESS LENGTH}}']))

                        elif not pd.isna(module_row['{{INPUT ADDRESS LENGTH}}']):
                            result.loc[module_index, '{{INPUT ADDRESS}}'] = str(int(inputAddress))
                            inputAddress += get_address(module_row['{{INPUT ADDRESS LENGTH}}'])

                            address = address_input_template.replace('{{INPUT ADDRESS}}', str(result.loc[module_index, '{{INPUT ADDRESS}}']))
                            address = address.replace('{{INPUT ADDRESS LENGTH}}', str(result.loc[module_index, '{{INPUT ADDRESS LENGTH}}']))


                        elif not pd.isna(module_row['{{OUTPUT ADDRESS LENGTH}}']):
                            result.loc[module_index, '{{OUTPUT ADDRESS}}'] = str(int(outputAddress))
                            outputAddress += get_address(module_row['{{OUTPUT ADDRESS LENGTH}}'])

                            address = address_output_template.replace('{{OUTPUT ADDRESS}}', str(result.loc[module_index, '{{OUTPUT ADDRESS}}']))
                            address = address.replace('{{OUTPUT ADDRESS LENGTH}}', str(int(result.loc[module_index, '{{OUTPUT ADDRESS LENGTH}}'])))

                        module_template = open(result.loc[module_index, 'template'], 'r', encoding='utf-8').read()
                        module = module_template.replace('{{DEVICE DT}}', result.loc[module_index, 'full device tag'])
                        module = module.replace('{{TYPE IDENTIFIER}}', result.loc[module_index, '{{TYPE IDENTIFIER}}'])
                        module = module.replace('{{SLOT NUMBER}}', str(int(result.loc[module_index, 'slot number'])))
                        module = module.replace('<!-- @slot:ADDRESS-->', address)
                        modules = modules + module

                    # every row needs unique plc tags
                    plctag_input = float()
                    plctag_output = float()
                    if not pd.isna(module_row['{{INPUT ADDRESS LENGTH}}']):
                        plctag_input = get_next_plctag_address(group_index.loc[module_index], result.loc[module_index, '{{INPUT PLC TAG DATA TYPE}}'], result.loc[module_group_df.iloc[0].name, '{{INPUT ADDRESS}}'])
                        result.loc[module_index, '{{INPUT PLC TAG ADDRESS}}'] = format_address(result.loc[module_index, '{{INPUT PLC TAG DATA TYPE}}'], plctag_input)
                        result.loc[module_index, '{{INPUT PLC TAG NAME}}'] = module_row['full device tag'] + channel_to_string(module_row['channel']) + '_IN'

                        result.loc[module_index, '{{INPUT PLC TAG NAME}}'] = module_row['full device tag'] + channel_to_string(module_row['channel']) + '_IN'
                        plcTag_inputs = plcTag_inputs + plcTag_input_template.replace('{{INPUT PLC TAG ADDRESS}}', result.loc[module_index, '{{INPUT PLC TAG ADDRESS}}'])
                        plcTag_inputs = plcTag_inputs.replace('{{INPUT PLC TAG NAME}}', result.loc[module_index, '{{INPUT PLC TAG NAME}}'])
                        plcTag_inputs = plcTag_inputs.replace('{{INPUT PLC TAG DATA TYPE}}', str(result.loc[module_index, '{{INPUT PLC TAG DATA TYPE}}']))
                        plcTag_inputs = plcTag_inputs.replace('{{PLC TAG COMMENT}}', xml.sax.saxutils.escape(str(result.loc[module_index, 'plc tag comment'])))

                    if not pd.isna(module_row['{{OUTPUT ADDRESS LENGTH}}']):
                        plctag_output = get_next_plctag_address(group_index.loc[module_index], result.loc[module_index, '{{OUTPUT PLC TAG DATA TYPE}}'], result.loc[module_group_df.iloc[0].name, '{{OUTPUT ADDRESS}}'])
                        result.loc[module_index, '{{OUTPUT PLC TAG ADDRESS}}'] = format_address(result.loc[module_index, '{{OUTPUT PLC TAG DATA TYPE}}'], plctag_output)
                        result.loc[module_index, '{{OUTPUT PLC TAG NAME}}'] = module_row['full device tag'] + channel_to_string(module_row['channel']) + '_OUT'

                        result.loc[module_index, '{{OUTPUT PLC TAG NAME}}'] = module_row['full device tag'] + channel_to_string(module_row['channel']) + '_OUT'
                        plcTag_outputs = plcTag_outputs + plcTag_output_template.replace('{{OUTPUT PLC TAG ADDRESS}}', str(result.loc[module_index, '{{OUTPUT PLC TAG ADDRESS}}']))
                        plcTag_outputs = plcTag_outputs.replace('{{OUTPUT PLC TAG NAME}}', result.loc[module_index, '{{OUTPUT PLC TAG NAME}}'])
                        plcTag_outputs = plcTag_outputs.replace('{{OUTPUT PLC TAG DATA TYPE}}', result.loc[module_index, '{{OUTPUT PLC TAG DATA TYPE}}'])
                        plcTag_outputs = plcTag_outputs.replace('{{PLC TAG COMMENT}}', xml.sax.saxutils.escape(result.loc[module_index, 'plc tag comment']))

            # modules
            station = station.replace('<!-- @slot:MODULES-->', modules)

        # for each module that doesn't need to be slotted in
        else:
            for subsequent_index, subsequent_row in station_group_df.iloc[1:].iterrows():
                address = str()
                if not pd.isna(subsequent_row['{{INPUT ADDRESS LENGTH}}']) and not pd.isna(subsequent_row['{{OUTPUT ADDRESS LENGTH}}']):
                    result.loc[subsequent_index, '{{INPUT ADDRESS}}'] = str(int(inputAddress))
                    inputAddress += get_address(subsequent_row['{{INPUT ADDRESS LENGTH}}'])
                    result.loc[subsequent_index, '{{OUTPUT ADDRESS}}'] = str(int(outputAddress))
                    outputAddress += get_address(subsequent_row['{{OUTPUT ADDRESS LENGTH}}'])

                    address = address_inputOutput_template.replace('{{INPUT ADDRESS}}', result.loc[subsequent_index, '{{INPUT ADDRESS}}'])
                    address = address.replace('{{INPUT ADDRESS LENGTH}}', str(int(result.loc[subsequent_index, '{{INPUT ADDRESS LENGTH}}'])))
                    address = address.replace('{{OUTPUT ADDRESS}}', result.loc[subsequent_index, '{{OUTPUT ADDRESS}}'])
                    address = address.replace('{{OUTPUT ADDRESS LENGTH}}', str(int(result.loc[subsequent_index, '{{OUTPUT ADDRESS LENGTH}}'])))

                elif not pd.isna(subsequent_row['{{INPUT ADDRESS LENGTH}}']):
                    result.loc[subsequent_index, '{{INPUT ADDRESS}}'] = str(int(inputAddress))
                    inputAddress += get_address(subsequent_row['{{INPUT ADDRESS LENGTH}}'])

                    address = address_input_template.replace('{{INPUT ADDRESS}}', result.loc[subsequent_index, '{{INPUT ADDRESS}}'])
                    address = address.replace('{{INPUT ADDRESS LENGTH}}', str(int(result.loc[subsequent_index, '{{INPUT ADDRESS LENGTH}}'])))

                elif not pd.isna(subsequent_row['{{OUTPUT ADDRESS LENGTH}}']):
                    result.loc[subsequent_index, '{{OUTPUT ADDRESS}}'] = str(int(outputAddress))
                    outputAddress += get_address(subsequent_row['{{OUTPUT ADDRESS LENGTH}}'])

                    address = address_output_template.replace('{{OUTPUT ADDRESS}}', result.loc[subsequent_index, '{{OUTPUT ADDRESS}}'])
                    address = address.replace('{{OUTPUT ADDRESS LENGTH}}', str(int(result.loc[subsequent_index, '{{OUTPUT ADDRESS LENGTH}}'])))

                if not pd.isna(subsequent_row['{{INPUT ADDRESS LENGTH}}']):
                    result.loc[subsequent_index, '{{INPUT PLC TAG ADDRESS}}'] = format_address(result.loc[subsequent_index, '{{INPUT PLC TAG DATA TYPE}}'], result.loc[subsequent_index, '{{INPUT ADDRESS}}'])
                    result.loc[subsequent_index, '{{INPUT PLC TAG NAME}}'] = subsequent_row['full device tag'] + channel_to_string(subsequent_row['channel']) + '_IN'

                    plcTag_inputs = plcTag_inputs + plcTag_input_template.replace('{{INPUT PLC TAG ADDRESS}}', result.loc[subsequent_index, '{{INPUT PLC TAG ADDRESS}}'])
                    plcTag_inputs = plcTag_inputs.replace('{{INPUT PLC TAG NAME}}', result.loc[subsequent_index, '{{INPUT PLC TAG NAME}}'])
                    plcTag_inputs = plcTag_inputs.replace('{{INPUT PLC TAG DATA TYPE}}', result.loc[subsequent_index, '{{INPUT PLC TAG DATA TYPE}}'])
                    plcTag_inputs = plcTag_inputs.replace('{{PLC TAG COMMENT}}', xml.sax.saxutils.escape(result.loc[subsequent_index, 'plc tag comment']))

                if not pd.isna(subsequent_row['{{OUTPUT ADDRESS LENGTH}}']):
                    result.loc[subsequent_index, '{{OUTPUT PLC TAG ADDRESS}}'] = format_address(result.loc[subsequent_index, '{{OUTPUT PLC TAG DATA TYPE}}'], result.loc[subsequent_index, '{{OUTPUT ADDRESS}}'])
                    result.loc[subsequent_index, '{{OUTPUT PLC TAG NAME}}'] = subsequent_row['full device tag'] + channel_to_string(subsequent_row['channel']) + '_OUT'

                    plcTag_outputs = plcTag_outputs + plcTag_output_template.replace('{{OUTPUT PLC TAG ADDRESS}}', result.loc[subsequent_index, '{{OUTPUT PLC TAG ADDRESS}}'])
                    plcTag_outputs = plcTag_outputs.replace('{{OUTPUT PLC TAG NAME}}', result.loc[subsequent_index, '{{OUTPUT PLC TAG NAME}}'])
                    plcTag_outputs = plcTag_outputs.replace('{{OUTPUT PLC TAG DATA TYPE}}', result.loc[subsequent_index, '{{OUTPUT PLC TAG DATA TYPE}}'])
                    plcTag_outputs = plcTag_outputs.replace('{{PLC TAG COMMENT}}', xml.sax.saxutils.escape(result.loc[subsequent_index, 'plc tag comment']))

                # continue build station
                station = station.replace('<!-- @slot:ADDRESS-->', address, 1)

                station = station.replace('{{TYPE IDENTIFIER 1}}', str(result.loc[subsequent_index, '{{TYPE IDENTIFIER 1}}']), 1)

        # plc tags
        plc_tag_table = plc_tag_table_template
        plc_tag_table = plc_tag_table.replace('{{STATION ID}}', result.loc[first_row_index, 'station id'])
        plc_tag_table = plc_tag_table.replace('<!-- @slot:PLC_TAGS-->', plcTag_inputs + plcTag_outputs)
        plc_tag_tables = plc_tag_tables + plc_tag_table
        # add stations (devices) together
        project_devices = station + project_devices

        # links
        project_link_interfaceToIoSystem = project_link_interfaceToIoSystem_template.replace('{{INTERFACE LINK NUMBER}}', str(result.loc[first_row_index, '{{INTERFACE LINK NUMBER}}']))
        project_link_interfaceToIoSystem = project_link_interfaceToIoSystem.replace('{{INTERFACE UUID}}', result.loc[first_row_index, '{{INTERFACE UUID}}'])
        project_link_interfaceToIoSystem = project_link_interfaceToIoSystem.replace('{{IO SYSTEM UUID}}', str(result.loc[first_row_index, '{{IO SYSTEM UUID}}']))
        project_link_nodeToSubnet = project_link_nodeToSubnet_template.replace('{{NODE LINK NUMBER}}', str(result.loc[first_row_index, '{{NODE LINK NUMBER}}']))
        project_link_nodeToSubnet = project_link_nodeToSubnet.replace('{{NODE UUID}}', result.loc[first_row_index, '{{NODE UUID}}'])
        project_link_nodeToSubnet = project_link_nodeToSubnet.replace('{{SUBNET UUID}}', str(result.loc[first_row_index, '{{SUBNET UUID}}']))
        project_links = project_link_nodeToSubnet + project_link_interfaceToIoSystem + project_links

    # subnet
    project_subnet_template = open("project_subnet.xml", 'r', encoding='utf-8').read()

    project_subnet = project_subnet_template.replace('{{SUBNET UUID}}', result.loc[index, '{{SUBNET UUID}}'])
    project_subnet = project_subnet.replace('{{SUBNET NUMBER}}', str(subnetNumber))
    project_subnets = project_subnets + project_subnet

    # device
    cpu_template = open(result.loc[index, 'template'], 'r', encoding='utf-8').read()
    cpu = cpu_template.replace('{{DEVICE DT}}', result.loc[index, 'full device tag'])
    cpu = cpu.replace('{{STATION ID}}', result.loc[index, 'station id'])
    cpu = cpu.replace('{{NODE UUID}}', result.loc[index, '{{NODE UUID}}'])
    cpu = cpu.replace('{{IO SYSTEM UUID}}', result.loc[index, '{{IO SYSTEM UUID}}'])
    cpu = cpu.replace('{{TYPE IDENTIFIER}}', result.loc[index, '{{TYPE IDENTIFIER}}'])
    cpu = cpu.replace('<!-- @slot:PLC_TAG_TABLES-->', plc_tag_tables)
    project_devices = cpu + project_devices

    # links
    project_link_nodeToSubnet = project_link_nodeToSubnet_template.replace('{{NODE LINK NUMBER}}', str(result.loc[index, '{{NODE LINK NUMBER}}']))
    project_link_nodeToSubnet = project_link_nodeToSubnet.replace('{{NODE UUID}}', result.loc[index, '{{NODE UUID}}'])
    project_link_nodeToSubnet = project_link_nodeToSubnet.replace('{{SUBNET UUID}}', result.loc[index, '{{SUBNET UUID}}'])
    project_links = project_links + project_link_nodeToSubnet

# insert into the project template
project = project_template.replace('<!-- @slot:SUBNETS-->', project_subnets)
project = project.replace('<!-- @slot:DEVICES-->', project_devices)
project = project.replace('<!-- @slot:LINKS-->', project_links)

# final clean up tasks and format
while "{{NEW UUID}}" in project:
    new_unique_id = str(uuid.uuid4())
    project = project.replace("{{NEW UUID}}", new_unique_id, 1)

# print the result in table form for debugging
# print(tabulate.tabulate(result, headers="keys", tablefmt="psql"))
result.to_csv('generated_table.csv', index=False)

# print the project and save the file, format it pretty first
dom = xml.dom.minidom.parseString(project)
pretty_xml = dom.toprettyxml(indent="  ")
cleaned_xml = re.sub(r'^\s*$\n', '', pretty_xml, flags=re.MULTILINE)
cleaned_xml = cleaned_xml.replace('\ufeff', '')
# print(cleaned_xml)
open('generated_project.aml', 'w', encoding='utf-8').write(cleaned_xml)
