"""Standalone Excel -> JSON (no GUI, no API call).

Code lifted unchanged from AframePrePostEngine 7.py (generateJSON + writeInputResults).

    python excel_to_json.py <workbook.xlsx> [output_folder]

Or from code:  from excel_to_json import excel_to_json
"""
import json
import os
import sys
import time

import pandas as pd


def generateJSON(file_name, folder_name):
    # start_time = time.time()

    # Read Input from Excel
    inputExcel = pd.ExcelFile(file_name)
    inDf = inputExcel.parse("PreProcessing")

    def get_value_or_default(df, row_idx, col_idx, default_value):
        """Retrieve a value from the DataFrame, handling out-of-bounds access and NaN values."""
        try:
            value = df.iloc[row_idx, col_idx] if not df.empty and col_idx < len(df.columns) else default_value
            return default_value if pd.isna(value) else value
        except IndexError:
            return default_value
    #############################################################
    #  pile geometry and mesh
    #############################################################
    L1 = inDf.iloc[0,5]
    full_length = inDf.iloc[0,6]
    plie_pipe_dia= inDf.iloc[0,7]
    plie_pipe_thick= inDf.iloc[0,8]
    numEle = int(inDf.iloc[0,9])
    aframe_pipe_dia = inDf.iloc[0,10]
    aframe_pipe_thick = inDf.iloc[0,11]
    algo = inDf.iloc[0,30]
    legCountFrame = inDf.iloc[0,31]
    corrLossinmm = inDf.iloc[0,12]
    projName = inDf.iloc[0,36]
    projNum = inDf.iloc[0,37]
    projEor = inDf.iloc[0,38]
    ProjCorrMeth = inDf.iloc[0,39]
    ProjCorrRess = inDf.iloc[0,40]
    projDesLife = inDf.iloc[0,41]
    projZinccoat = inDf.iloc[0,42]
    projReportData = [projName,projNum,projEor,ProjCorrMeth,ProjCorrRess,projDesLife,projZinccoat]
    project_name = projName
    considerConc = inDf.iloc[0,13]
    concDia = inDf.iloc[0,14]
    yeildsteel = inDf.iloc[0,15]
    elasticMod = inDf.iloc[0,16]
    compStrength = inDf.iloc[0,17]
    ultcompStrength = inDf.iloc[0,18]
    branches = inDf.iloc[0,19]
    numofDiv = inDf.iloc[0,20]
    numofSubDiv = inDf.iloc[0,21]
    numofDivSteel = inDf.iloc[0,22]
    usr_email =  inDf.iloc[0,56]
    frame_stress_limit = get_value_or_default(inDf, 0, 57, 1)
    pile_stress_limit = get_value_or_default(inDf, 0, 58, 1)
    bha_offset = get_value_or_default(inDf, 0, 64, 0)
    array_z_spring = get_value_or_default(inDf, 0, 65, 1)
    motor_z_spring = get_value_or_default(inDf, 0, 66, 1)
    fix_for_motor = get_value_or_default(inDf, 0, 67, 0)
    frame_ver = get_value_or_default(inDf, 0, 68, "v1.0")
    frame_ht = get_value_or_default(inDf, 0, 73, 6.0)
    array_cross_tube = get_value_or_default(inDf, 0, 74, "140x61x2_60")
    pile_thick_priority = get_value_or_default(inDf, 0, 75, 1)
    hz_cross_bar = get_value_or_default(inDf, 0, 76, 0)
    top_bar = get_value_or_default(inDf, 0, 77, "Rect")
    head_frame_dia = get_value_or_default(inDf, 0, 78, aframe_pipe_dia)
    head_frame_thick = get_value_or_default(inDf, 0, 79, aframe_pipe_thick)
    head_to_leg_release = get_value_or_default(inDf, 0, 80, 0)
    outer_dia_modifier = get_value_or_default(inDf, 192, 1, 1.0)
    pilethick_modifier = get_value_or_default(inDf, 193, 1, 0.5)
    hybrid_pile = get_value_or_default(inDf, 0, 81, 0)
    hybrid_pipe_dia = get_value_or_default(inDf, 0, 82, plie_pipe_dia)
    hybrid_pipe_thick = get_value_or_default(inDf, 0, 83, plie_pipe_thick)
    hybrid_pipe_length = get_value_or_default(inDf, 0, 84, 0)
    dual_check_order = get_value_or_default(inDf, 0, 85, 1)
    shim_status = get_value_or_default(inDf, 0, 86, 1)
    release_both = get_value_or_default(inDf, 0, 87, 0)
    design_code = get_value_or_default(inDf, 0, 88, "US")
    canada_check_mode = get_value_or_default(inDf, 0, 89, "Standard")
    sls_top_deflection = get_value_or_default(inDf, 0, 90, 0)
    sls_grade_deflection = get_value_or_default(inDf, 0, 91, 0)
    sls_stress_limit = get_value_or_default(inDf, 0, 92, 5.0)
    hr_cbar_section_rev = get_value_or_default(inDf, 0, 93, "Old")
    risa_xlsx_export = get_value_or_default(inDf, 0, 94, "No")
    # Switches added 2026-10 for the channel/pipe code-check work. The Excel PreProcessing sheet
    # does not carry these columns yet, so each falls back to its default (= the corrected
    # behaviour) until the column exists. See NEW_EXCEL_SWITCHES.md for the list to add.
    channel_engine = get_value_or_default(inDf, 0, 95, "Static")
    # Defaults to "LegacyMax". A workbook written before this column existed has nothing in
    # 96, and must keep combining the two bending terms the way it did when its project was
    # issued. "Sum" is the correct reading of H1 and is what a new job should set.
    h1_biaxial = get_value_or_default(inDf, 0, 96, "LegacyMax")
    # Defaults to "No". A workbook written before this column existed has nothing in 97,
    # and must keep computing the way it did when its project was issued - switching the
    # refusal on for it would change an old job's results with no input asking for it.
    pipe_dt_limit_check = get_value_or_default(inDf, 0, 97, "No")
    above_grade_corrosion = get_value_or_default(inDf, 0, 98, "Corroded")
    # HP75's cross brace across the pile tops, offered on v2.0_new and v2.0_Dual.
    # 0 = no brace, which is what every project before this had. A workbook written
    # before column 99 existed has nothing there and keeps that.
    hz_bar_at_pile_top = get_value_or_default(inDf, 0, 99, 0)
    # Height of the pin connector a v2.0 frame sits on when shim_status = No, in mm.
    # 128.778 mm = 5.07 in is the detailed value and the default, so a workbook written
    # before column 100 existed behaves exactly as it did. v2.0 only - HP75 carries the
    # connector in its own geometry and ignores this.
    shim_offset_mm = get_value_or_default(inDf, 0, 100, 128.778)
    # print('hybrid_pipe_length_json',hybrid_pipe_length)
    # print('outer_dia_modifier',outer_dia_modifier)
    # print('pilethick_modifier', pilethick_modifier)

    consider_coeff = get_value_or_default(inDf, 0, 60, 0)
    coeff_rc = get_value_or_default(inDf, 0, 61, 1)
    coeff_design_life = get_value_or_default(inDf, 0, 62, 65)

    calibration_coeff = {'consider_coeff':consider_coeff,'risk_cat_coeff':coeff_rc,'design_life_coeff':coeff_design_life}
    cocnProps = {'Consider': considerConc, 'concDia': concDia, 'Yeildsteel': yeildsteel,'ElasticMod': elasticMod,'Comp Strength': compStrength,'Ulti Comp Strength': ultcompStrength,'Branches': branches,'No of Div': numofDiv,'No of Sub Div': numofSubDiv,'No of Div Steel': numofDivSteel}

    loadCaseopt = inDf.iloc[0,24]
    startLoad = inDf.iloc[0,25]
    endLoad = inDf.iloc[0,26]
    loadInc = inDf.iloc[0,27]
    typeofLoad = inDf.iloc[0,28]
    frameOption = inDf.iloc[0,29]
    pdelOption = inDf.iloc[0,43]
    fiberOption = inDf.iloc[0,44]
    compswapOption = inDf.iloc[0,45]
    unbrace_option = inDf.iloc[0,46]
    unbrace_length = inDf.iloc[0,47]

    loadOptions = {'Load Case': loadCaseopt, 'Start Load': startLoad, 'End Load': endLoad,'Load Increment': loadInc,'Load Type': typeofLoad,'Frame Type': frameOption,'PDelta': pdelOption,'Fiber': fiberOption,'Compression Swap':compswapOption,'Unbrace Option':unbrace_option,'Unbrace Length':unbrace_length}

    layer_count = inDf.iloc[37,1]

    soil_Name = []
    soil_layer = []
    layer_depth = []
    layerStart = []
    layerEnd = []
    for i in range(int(layer_count)):
        i = i + 1
        soil_layer.append(inDf.iloc[38,i])
        layer_depth.append(inDf.iloc[39,i])
        layerStart.append(inDf.iloc[40,i])
        layerEnd.append(inDf.iloc[41,i])
        soil_Name.append(inDf.iloc[58,i])

    lat_neglegt = inDf.iloc[0, 55]

    #############################################################
    #  soil properties
    #############################################################
    gammaStart = []
    gammaEnd = []
    phiStart = []
    phiEnd = []
    cuStart = []
    cuEnd = []
    kpyStart = []
    kpyEnd = []
    e50Start = []
    e50End = []
    pMultiStart = []
    pMultiEnd = []
    rqdStart = []
    rqdEnd = []

    for i in range(int(layer_count)):
        i = i + 1
        gammaStart.append(inDf.iloc[42,i])
        gammaEnd.append(inDf.iloc[43,i])
        phiStart.append(inDf.iloc[44,i])
        phiEnd.append(inDf.iloc[45,i])
        cuStart.append(inDf.iloc[46,i])
        cuEnd.append(inDf.iloc[47,i])
        kpyStart.append(inDf.iloc[48,i])
        kpyEnd.append(inDf.iloc[49,i])
        e50Start.append(inDf.iloc[50,i])
        e50End.append(inDf.iloc[51,i])
        pMultiStart.append(inDf.iloc[52,i])
        pMultiEnd.append(inDf.iloc[53,i])
        rqdStart.append(inDf.iloc[54,i])
        rqdEnd.append(inDf.iloc[55,i])

    layer_pmul_count = inDf.iloc[61,1]
    pmulti_switch = inDf.iloc[61,2]
    layerPmulti = []
    pmulti_factor = []
    for i in range(int(layer_pmul_count)):
        i = i + 1
        layerPmulti.append(inDf.iloc[59,i])
        pmulti_factor.append(inDf.iloc[60,i])

    pMultiplier = {'Consider P Factor': pmulti_switch, 'Layer P-Factor': layerPmulti, 'P-Factor': pmulti_factor}

    # pileGeoInput = {'Soil Layer': soil_Name, 'Layer Depth': layer_depth, 'Layer Start': layerStart,
    #                 'Layer End': layerEnd,
    #                 'Gamma Start': gammaStart, 'Gamma End': gammaEnd, 'Phi Start': phiStart, 'Phi End': phiEnd,
    #                 'Cu Start': cuStart, 'Cu End': cuEnd, 'Kpy Start': kpyStart, 'Kpy End': kpyEnd,
    #                 'e50 Start': e50Start, 'e50 End': e50End, 'RQD Start': rqdStart, 'RQD End': rqdEnd,
    #                 'pMultiStart': pMultiStart, 'pMultiEnd': pMultiEnd}
    if lat_neglegt > 0:
        pileGeoInputjson = {'Lateral Neglect':lat_neglegt,'Soil Layer': soil_layer, 'Soil Name': soil_Name, 'Layer Depth': layer_depth,
                            'Layer Start': layerStart,
                            'Layer End': layerEnd,
                            'Gamma Start': gammaStart, 'Gamma End': gammaEnd, 'Phi Start': phiStart, 'Phi End': phiEnd,
                            'Cu Start': cuStart, 'Cu End': cuEnd, 'Kpy Start': kpyStart, 'Kpy End': kpyEnd,
                            'e50 Start': e50Start, 'e50 End': e50End, 'RQD Start': rqdStart, 'RQD End': rqdEnd,
                            'pMultiStart': pMultiStart, 'pMultiEnd': pMultiEnd}
    else:
        pileGeoInputjson = {'Soil Layer': soil_layer, 'Soil Name': soil_Name, 'Layer Depth': layer_depth,
                            'Layer Start': layerStart,
                            'Layer End': layerEnd,
                            'Gamma Start': gammaStart, 'Gamma End': gammaEnd, 'Phi Start': phiStart, 'Phi End': phiEnd,
                            'Cu Start': cuStart, 'Cu End': cuEnd, 'Kpy Start': kpyStart, 'Kpy End': kpyEnd,
                            'e50 Start': e50Start, 'e50 End': e50End, 'RQD Start': rqdStart, 'RQD End': rqdEnd,
                            'pMultiStart': pMultiStart, 'pMultiEnd': pMultiEnd}

    corrSwitch = inDf.iloc[185,1]
    corrMethod = inDf.iloc[186,1]
    resistivity = inDf.iloc[187,1]
    designLife = inDf.iloc[188,1]
    zincCoating = inDf.iloc[189,1]
    customWtLoss = inDf.iloc[190,1]

    corrDatajson = {'Consider Corrosion': corrSwitch, 'Corrosion Method': corrMethod,
                'Resistivity': resistivity, 'Design Life': designLife, 'Zinc Coating': zincCoating,
                'Custom Loss': customWtLoss, 'outer_dia_modifier':outer_dia_modifier,'pilethick_modifier':pilethick_modifier}

    # writeResults(folder_name, pileGeoInput, 'pileGeoInput')

    #############################################################
    #  pile Loading
    #############################################################
    pile_count = inDf.iloc[137,1]

    pierTitle = []
    lateralPile = []
    momentPile = []
    axialPile = []
    zDirPile = []
    pier_type = []
    frame_fy = []
    pile_fy = []
    post_ht_list = []
    dead_load = []
    head_fy = []
    load_type = []

    for i in range(int(pile_count)):
        i = i + 1
        pierTitle.append(inDf.iloc[139,i])
        lateralPile.append(inDf.iloc[140,i])
        momentPile.append(inDf.iloc[141,i])
        axialPile.append(inDf.iloc[142,i])
        zDirPile.append(inDf.iloc[143,i])
        pier_type.append(inDf.iloc[144, i])
        frame_fy.append(inDf.iloc[145, i])
        pile_fy.append(inDf.iloc[146, i])
        post_ht_list.append(inDf.iloc[149, i])
        dead_load.append(inDf.iloc[150, i] if not pd.isna(inDf.iloc[150, i]) else 0)
        head_fy.append(inDf.iloc[151, i])
        load_type.append(inDf.iloc[152, i] if not pd.isna(inDf.iloc[152, i]) else 'ULS')

    frame_dim_count = inDf.iloc[159,1]

    frame_dia_list = []
    frame_thick_list = []

    for i in range(int(frame_dim_count)):
        i = i + 1
        frame_dia_list.append(inDf.iloc[161,i])
        frame_thick_list.append(inDf.iloc[162,i])

    pile_dim_count = inDf.iloc[160, 1]

    pile_dia_list = []
    pile_thick_list = []

    for i in range(int(pile_dim_count)):
        i = i + 1
        pile_dia_list.append(inDf.iloc[163,i])
        pile_thick_list.append(inDf.iloc[164,i])

    head_dim_count = inDf.iloc[158, 1]

    head_dia_list = []
    head_thick_list = []

    for i in range(int(head_dim_count)):
        i = i + 1
        head_dia_list.append(inDf.iloc[165,i])
        head_thick_list.append(inDf.iloc[166,i])

    auto_pile_dimentions = {'Aframe Dia': frame_dia_list, 'Aframe Thick': frame_thick_list, 'Pile Dia': pile_dia_list,
                      'Pile Thick': pile_thick_list,'Head Dia': head_dia_list,
                      'Head Thick': head_thick_list}

    vr_soil_count = inDf.iloc[167, 1]
    vr_soil_type = []
    vr_layer_depth = []
    vr_unit_weight = []
    vr_soil_val = []
    vr_skin_frition_down = []
    vr_skin_frition_up = []
    vr_end_bearing = []
    vr_equvalent_spt = []

    for i in range(int(vr_soil_count)):
        i = i + 1
        vr_soil_type.append(inDf.iloc[168,i])
        vr_layer_depth.append(inDf.iloc[169,i])
        vr_unit_weight.append(inDf.iloc[170, i])
        vr_soil_val.append(inDf.iloc[171, i])
        vr_skin_frition_down.append(inDf.iloc[172, i])
        vr_skin_frition_up.append(inDf.iloc[173, i])
        vr_end_bearing.append(get_value_or_default(inDf, 174, i, 0))
        vr_equvalent_spt.append(get_value_or_default(inDf, 175, i, 0))

    vr_soil_layer = {'Soil Type':vr_soil_type,'Layer Depth':vr_layer_depth,'Unit Weight':vr_unit_weight,'Soil Value':vr_soil_val,'Skin friction down':vr_skin_frition_down,'Skin friction up':vr_skin_frition_up,'End Bearing':vr_end_bearing,'Equivalent SPT':vr_equvalent_spt}

    check_version = get_value_or_default(inDf, 178, 3, '1.1.5')
    new_versions = ['1.1.6','1.1.7','1.1.8','1.1.9','1.2.0','1.2.1','1.2.2']
    if check_version in new_versions:
        check_vertical = get_value_or_default(inDf, 178, 1, 1)
    else:
        check_vertical = 0

    if check_version in new_versions:
        blade_count = inDf.iloc[176, 19]
    else:
        blade_count = inDf.iloc[175, 1]
    blade_sizes =[]
    blade_height = []

    for i in range(int(blade_count)):
        i = i + 1
        blade_sizes.append(inDf.iloc[176,i])
        blade_height.append(inDf.iloc[177,i])

    vr_blade_dimentions = {'Blade Size':blade_sizes,'Blade Height':blade_height}
    # check_vertical = inDf.iloc[178, 1]

    vr_frost_Depth = inDf.iloc[179, 1]
    vr_frost_pressure = inDf.iloc[180, 1]
    vr_max_embed = inDf.iloc[181, 1]
    vr_embed_inc = inDf.iloc[182, 1]
    vr_fos_up = get_value_or_default(inDf, 183, 1, 1.5)
    vr_fos_down = get_value_or_default(inDf, 184, 1, 1.5)
    pile_type = get_value_or_default(inDf, 191, 1, 'Blade')

    vertical_check_data = {'Check Vertical':check_vertical,'Frost Depth': vr_frost_Depth, 'Frost Pressure': vr_frost_pressure, 'Max Embed': vr_max_embed,
                      'Embed Increment': vr_embed_inc,'FOS Up':vr_fos_up,'FOS Down':vr_fos_down,'Pile Type':pile_type,'Soil Prameter':vr_soil_layer,'Blade Dimentions':vr_blade_dimentions}

    if legCountFrame == 'Array':
        node2 = []
        node3 = []
        node4 = []
        node5 = []
        node6 = []
        # node7 = []
        for i in range(int(3)):
            i = i + 1
            node2.append(inDf.iloc[102,i])
            node3.append(inDf.iloc[103,i])
            node4.append(inDf.iloc[104,i])
            node5.append(inDf.iloc[105,i])
            node6.append(inDf.iloc[106,i])
            # node7.append(inDf.iloc[107,i])

        nodes = [node2, node3, node4, node5, node6]
    elif legCountFrame == 'Motor':
        node2 = []
        node4 = []
        node6 = []
        node8 = []
        node9 = []
        node10 = []
        node11 = []
        node12 = []
        node13 = []
        node14 = []
        node15 = []
        node16 = []
        for i in range(int(3)):
            i = i + 1
            node2.append(inDf.iloc[120,i])
            node4.append(inDf.iloc[121,i])
            node6.append(inDf.iloc[122,i])
            node8.append(inDf.iloc[123,i])
            node9.append(inDf.iloc[124,i])
            node10.append(inDf.iloc[125,i])
            node11.append(inDf.iloc[126,i])
            node12.append(inDf.iloc[127,i])
            node13.append(inDf.iloc[128,i])
            node14.append(inDf.iloc[129,i])
            node15.append(inDf.iloc[130,i])
            node16.append(inDf.iloc[131,i])
        ht_inc = inDf.iloc[132,1]
        load_ht_inc = inDf.iloc[133,1]
        load_node = inDf.iloc[134,1]
        nodes = [node2, node4, node6, node8, node9,node10,node11,node12,node13,node14,node15,node16,ht_inc,load_ht_inc,load_node]
    else:
        print('No Valid Frame Selected')

    node2_arr = []
    node3_arr = []
    node4_arr = []
    node5_arr = []
    node6_arr = []
    # node7 = []
    for i in range(int(3)):
        i = i + 1
        node2_arr.append(inDf.iloc[102, i])
        node3_arr.append(inDf.iloc[103, i])
        node4_arr.append(inDf.iloc[104, i])
        node5_arr.append(inDf.iloc[105, i])
        node6_arr.append(inDf.iloc[106, i])

    nodes_arr = [node2_arr, node3_arr, node4_arr, node5_arr, node6_arr]

    node2_mot = []
    node4_mot = []
    node6_mot = []
    node8_mot = []
    node9_mot = []
    node10_mot = []
    node11_mot = []
    node12_mot = []
    node13_mot = []
    node14_mot = []
    node15_mot = []
    node16_mot = []
    for i in range(int(3)):
        i = i + 1
        node2_mot.append(inDf.iloc[120,i])
        node4_mot.append(inDf.iloc[121,i])
        node6_mot.append(inDf.iloc[122,i])
        node8_mot.append(inDf.iloc[123,i])
        node9_mot.append(inDf.iloc[124,i])
        node10_mot.append(inDf.iloc[125,i])
        node11_mot.append(inDf.iloc[126,i])
        node12_mot.append(inDf.iloc[127,i])
        node13_mot.append(inDf.iloc[128,i])
        node14_mot.append(inDf.iloc[129,i])
        node15_mot.append(inDf.iloc[130,i])
        node16_mot.append(inDf.iloc[131,i])
    ht_inc = inDf.iloc[132,1]
    load_ht_inc = inDf.iloc[133,1]
    load_node = inDf.iloc[134,1]
    nodes_mot = [node2_mot, node4_mot, node6_mot, node8_mot, node9_mot,node10_mot,node11_mot,node12_mot,node13_mot,node14_mot,node15_mot,node16_mot,ht_inc,load_ht_inc,load_node]
        # node7.append(inDf.iloc[107,i])


    nodes_auto = {'Array Frame':nodes_arr, 'Motor Frame':nodes_mot}

    # pileLoadInputs = {'Pier Name': pierTitle, 'Lateral(kN)': lateralPile, 'Moment(kN-m)': momentPile,
    #                   'Axial(kN)': axialPile,'Downward(lbs)': downwardPile, 'Uplift(lbs)': upliftPile}
    pileLoadInputs = {'Pier Name': pierTitle, 'Lateral': lateralPile, 'Moment': momentPile,
                      'Axial': axialPile, 'Z Load':zDirPile,'Pier Type':pier_type,'Frame Fy':frame_fy,'Pile Fy':pile_fy,'Post Height':post_ht_list,'Dead Load':dead_load,'Head Fy':head_fy,'Load Type':load_type}

    pile_count_multi = inDf.iloc[110,1]

    pierTitle_multi = []
    lateralPile_multi = []
    momentPile_multi = []
    axialPile_multi = []

    for i in range(int(pile_count_multi)):
        i = i + 1
        pierTitle_multi.append(inDf.iloc[112,i])
        lateralPile_multi.append(inDf.iloc[113,i])
        momentPile_multi.append(inDf.iloc[114,i])
        axialPile_multi.append(inDf.iloc[115,i])
    # writeResults(folder_name, pileLoadInputs, 'pileLoadInputs')
    pileLoadInputs_multi = {'Pier Name': pierTitle_multi, 'Lateral': lateralPile_multi, 'Moment': momentPile_multi,
                      'Axial': axialPile_multi}

    pile_count_sigle = inDf.iloc[75,1]

    pierTitle_sigle = []
    lateralPile_sigle = []
    momentPile_sigle = []
    axialPile_sigle = []
    zDirPile_sigle = []

    for i in range(int(pile_count_sigle)):
        i = i + 1
        pierTitle_sigle.append(inDf.iloc[77,i])
        lateralPile_sigle.append(inDf.iloc[78,i])
        momentPile_sigle.append(inDf.iloc[79,i])
        axialPile_sigle.append(inDf.iloc[80,i])
        zDirPile_sigle.append(inDf.iloc[81,i])

    pileLoadInputs_single = {'Pier Name': pierTitle_sigle, 'Lateral': lateralPile_sigle, 'Moment': momentPile_sigle,
                      'Axial': axialPile_sigle, 'Z Load':zDirPile_sigle}

    fy_steel = inDf.iloc[0,33]
    e_steel = inDf.iloc[0,34]
    min_embed =inDf.iloc[0,49]
    max_embed = inDf.iloc[0, 50]
    embed_inc = inDf.iloc[0, 51]
    top_def_lim = inDf.iloc[0, 52]
    grd_def_lim = inDf.iloc[0, 53]

    pileDesSetting = {'App Type':"Aframe",'No of Elements': numEle,'Pile Length':full_length,'Pile pipe dia':plie_pipe_dia,'Pile pipe thick':plie_pipe_thick,'Aframe pipe dia':aframe_pipe_dia,'Aframe pipe thick':aframe_pipe_thick,'Pier Name': pierTitle,'Algo':algo,'Leg Count':legCountFrame,'Fy Steel':fy_steel,'E Steel':e_steel,'Corr Loss':corrLossinmm, 'Report Data':projReportData,'Auto Dimentions':auto_pile_dimentions,'Min Embed':min_embed,'Max Embed':max_embed,'Embed Increment':embed_inc,'Top Deflection':top_def_lim,'Grade Defelction':grd_def_lim,'Frame Stress Limit':frame_stress_limit,'Pile Stress Limit':pile_stress_limit,'BHA_offset':bha_offset,'Array_Z_Spring':array_z_spring,'Motor_Z_Spring':motor_z_spring,'Fix_for_motor':fix_for_motor,'frame_version':frame_ver,'frame_height':frame_ht,'array_cross_tube':array_cross_tube,'pile_thick_priority':pile_thick_priority,'hz_cross_bar':hz_cross_bar,'top_bar':top_bar,'Head_frame_dia':head_frame_dia,'Head_frame_thick':head_frame_thick,'head_to_leg_release':head_to_leg_release,'hybrid_pile':hybrid_pile,'hybrid_pipe_dia':hybrid_pipe_dia,'hybrid_pipe_thick':hybrid_pipe_thick,'hybrid_pipe_length':hybrid_pipe_length,'dual_check_order':dual_check_order,'shim_status':shim_status,'release_both':release_both,'design_code':design_code,'Canada Check Mode':canada_check_mode,'SLS Top Deflection':sls_top_deflection,'SLS Grade Deflection':sls_grade_deflection,'SLS Stress Limit':sls_stress_limit,'HR C_Bar Section Rev':hr_cbar_section_rev,'RISA XLSX Export':risa_xlsx_export,
                      'Channel Engine':channel_engine,'H1 Biaxial':h1_biaxial,
                      'Pipe D/t Limit Check':pipe_dt_limit_check,
                      'Above Grade Corrosion':above_grade_corrosion,
                      'HZ_BAR_AT_PILE_TOP':hz_bar_at_pile_top,
                      'Shim Offset (mm)':shim_offset_mm}



    # writeResults(folder_name, verInput, 'verInput')

    #############################################################
    # Step 2 - Soil Pile Analysis
    #############################################################
    dummy_data = {
    "General Settings": {
        "Min Embed": 6,
        "Max Embed": 15,
        "Embed Increment": 0.5,
        "No of Elements": 500,
        "Design Mode": 1,
        "Section Type": "W6",
        "Pier Name": [
            "SAP"
        ],
        "Min Section": [
            1
        ],
        "Max Section": [
            7
        ],
        "Top Deflection": 4,
        "Grade Deflection": 1,
        "Bottom Deflection": 0.1,
        "Fixity depth": 2,
        "Algo": 1
    },
    "Load Application": 5.75,
    "Pier Height": 5,
    "Corrosion Details": {
        "Consider Corrosion": [
            0
        ],
        "Corrosion Method": [
            2
        ],
        "Resistivity": [
            3000
        ],
        "Design Life": [
            30
        ],
        "Zinc Coating": [
            3
        ],
        "Custom Loss": [
            0
        ]
    },
    "Soil Parameters": {
        "Soil Layer": [
            9
        ],
        "Soil Name": [
            "Sand (Reese)"
        ],
        "Layer Depth": [
            20
        ],
        "Layer Start": [
            5.75
        ],
        "Layer End": [
            25.75
        ],
        "Gamma Start": [
            120
        ],
        "Gamma End": [
            120
        ],
        "Phi Start": [
            33.5
        ],
        "Phi End": [
            33.5
        ],
        "Cu Start": [
            0
        ],
        "Cu End": [
            0
        ],
        "Kpy Start": [
            0
        ],
        "Kpy End": [
            0
        ],
        "e50 Start": [
            0
        ],
        "e50 End": [
            0
        ],
        "RQD Start": [
            0
        ],
        "RQD End": [
            0
        ],
        "pMultiStart": [
            1
        ],
        "pMultiEnd": [
            1
        ]
    },
    "Pier Head Loads": {
        "Pier Name": [
            "SAP",
        ],
        "Lateral": [
            1236
        ],
        "Moment": [
            -11631
        ],
        "Axial": [
            1390
        ],
        "Downward": [
            2341
        ],
        "Uplift": [
            300
        ]
    },
    "Seismic Parameters": {
        "R": 0,
        "Ss": 0,
        "S1": 0,
        "Sms": 0,
        "Sm1": 0,
        "Sds": 0,
        "Sd1": 0
    },
    "Seismic Tracker Data": {
        "Slope": 3.435,
        "RC": 2,
        "Wing": 1,
        "Exterior DL Left wing": [
            0
        ],
        "Exterior DL Right wing": [
            0
        ],
        "Interior DL Left wing": [
            0
        ],
        "Interior DL Right wing": [
            0
        ],
        "Exterior Pier count": 0,
        "Interior Pier count": 0,
        "Ground Snow": 0,
        "Snow PLF": 0,
        "Tracker Length": 0
    },
    "Vertical Site Data": {
        "Neglect Top Soil": 0,
        "End Bearing": 2000,
        "Consider Frost": 0,
        "Frost Pressure": 0,
        "Frost Depth": 0
    },
    "Vertical Soil Parameter": {
        "Soil Layer Depth": [
            15
        ],
        "Skin Friction Up": [
            160
        ],
        "Skin Friction Down": [
            160
        ]
    },
    "P Multiplier": {
        "Consider P Factor": 0,
        "Layer P-Factor": [
            5.75,
            9.75
        ],
        "P-Factor": [
            1,
            1
        ]
    }
    }
    siteDetails = {'Project Name': project_name, 'Project Number': projNum, 'EOR': projEor, 'Email': usr_email}
    # sfatInput = {'General Settings':pileDesSetting,'Load Application': L1,'Corrosion Details': corrDatajson, 'Soil Parameters': pileGeoInputjson,'Pier Head Loads':pileLoadInputs,'Seismic Parameters':seismicParameter,'Seismic Tracker Data':siteSeisData,'Vertical Site Data':verSiteInput,'Vertical Soil Parameter':verSoilLayer,'Mom Stress Limit':stressLimit}
    sfatInput = {'General Settings': pileDesSetting, 'Load Application': L1,
                 'Soil Parameters': pileGeoInputjson, 'Pier Head Loads': pileLoadInputs,
                 'P Multiplier': pMultiplier,'Nodes':nodes,'Concrete Props':cocnProps,'Load Options':loadOptions,'Multiple Loads':pileLoadInputs_multi,'Single Load':pileLoadInputs_single,'Node Auto':nodes_auto,'Verical Site Data':vertical_check_data,'Corrosion Details':corrDatajson,'calibration_coeff':calibration_coeff,'Site Information':siteDetails}

    combinedinput = dummy_data.copy()
    combinedinput['Site Information'] = siteDetails
    combinedinput["bypass_val"] = sfatInput

    writeInputResults(folder_name, combinedinput, f'sfatInput_dummy_{project_name}')
    writeInputResults(folder_name, sfatInput, f'sfatInput_{project_name}')
    input_filename = f'sfatInput_{project_name}'
    input_filename_dummy = f'sfatInput_dummy_{project_name}'

    return input_filename_dummy,input_filename,project_name
    # print('==================JSON File Created====================')

    # end_time = time.time()
    # print('Total time elapsed', end_time - start_time, 'seconds')

def writeInputResults(folder_name, dictionary, name):
    def round_num(val):
        if isinstance(val, float):
            return round(val, 4)
        if isinstance(val, dict):
            return {k: round_num(v) for k, v in val.items()}
        elif isinstance(val, list):
            return [round_num(i) for i in val]
        else:
            return val

    dictionary = round_num(dictionary)
    json_object = json.dumps(dictionary, indent=4)
    # Writing to sample.json
    with open(f"{folder_name}/{name}.json", "w") as outfile:
        outfile.write(json_object)


def excel_to_json(excel_path, out_folder="."):
    """Read the 'PreProcessing' sheet and write the API input JSON files.

    Returns (data, paths): data is the full input dict (what gets sent to the API),
    paths are the two files written (dummy/full input and the bypass input).
    """
    os.makedirs(out_folder, exist_ok=True)
    dummy_name, input_name, project = generateJSON(excel_path, out_folder)
    dummy_path = os.path.join(out_folder, dummy_name + ".json")
    input_path = os.path.join(out_folder, input_name + ".json")
    with open(dummy_path, encoding="utf-8") as f:
        data = json.load(f)
    return data, {"project": project, "input_json": dummy_path, "bypass_json": input_path}


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    _, info = excel_to_json(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else ".")
    print(json.dumps(info, indent=2))
