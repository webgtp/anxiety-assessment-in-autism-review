inputFileName = 'Systematic review data extraction.xlsx'
outputFileName = 'data synthesis main table.xlsx'
outputFileNameTwo = 'Counts of assessment tools.xlsx'
outputFileNameThress = 'study summary table.xlsx'
outputFileNameFour = 'Frequency of measurement target.xlsx'
outputFileNameFive = 'Geographic condesation of publication.xlsx'
outputFileNameSix = 'Sample Size.xlsx'
outputFileNameSeven = 'Sample Size合计.xlsx'
outputFileNameEight = 'Quality assessment_types.xlsx'

import pandas as pd
import re
import openpyxl
from openpyxl import load_workbook

def is_number(s):
    try:
      int(s)
      return True
    except ValueError:
        pass
    return False

excel = pd.ExcelFile(inputFileName)
Data = pd.read_excel(excel,sheet_name='Data extraction- Autism',header=[0, 1])
framework = pd.read_excel(excel,sheet_name='Synthesis framework')

wbd = load_workbook(inputFileName)
wsd = wbd['Data extraction- Autism']

def get_cell_style(header_name: str, row_number: int, header_row: int = 1) -> dict:
    header_cell = None
    for cell in ws[header_row]:
        if cell.value == header_name:
            header_cell = cell
            break
    if not header_cell:
        raise print("Header not found")
    col_number = header_cell.column
    address = f"{chr(64 + col_number)}{row_number}"
    cell_work = wsop.Range(address)

    return {
    }

def get_last_part(text):
    last_dash_index = text.rfind('-')

    if last_dash_index != -1:
        return text[last_dash_index + 1:]
    else:
        return ''

def is_na(value):
    return pd.isna(value) or str(value).lower() == 'n/a' or str(value).lower() == 'n\a' 

def find_funRow(row,value):
   return row[row.index.values[[i for i, tup in enumerate(row.index.values) if value in tup]][0][0],row.index.values[[i for i, tup in enumerate(row.index.values) if value in tup]][0][1]]

def find_funRowName(row,value):
   return row.index.values[[i for i, tup in enumerate(row.index.values) if value in tup]][0][0],row.index.values[[i for i, tup in enumerate(row.index.values) if value in tup]][0][1]    

workHead1 = framework.iloc[0]
workHead2 = framework.iloc[1]
new_data = []
new_data_two = []
new_data_thress = [] 
new_data_fruo = []
new_data_five = []
new_data_six = []
new_data_eight = []
for index, row in Data.iloc[0:].iterrows():
    excel_row = index + 3
    workA = str(find_funRow(row,'Anxiety Tools & Measures')).strip()
    workI = find_funRow(row,'Adaptation of tool')
    count = Data[Data[find_funRowName(row,'Anxiety Tools & Measures')].apply(lambda x: str(x).strip()) == workA].shape[0]
    workB = find_funRow(row,'Paper (reference)')
    workC = find_funRow(row,'Country/Region')
    unique_matches = set(re.findall(r'\b\d{4}\b', workB))
    filtered_matches = [int(num) for num in unique_matches if 1940 <= int(num) <= 2030]
    workD = ', '.join(map(str, filtered_matches))
    workE = ''
    workEtpye = ''
    if not is_na(find_funRow(row,'Published or Grey?')):
       workE += str(find_funRow(row,'Published or Grey?')).strip() + ': '
    if not is_na(find_funRow(row,'Type of paper')):
       workE += str(find_funRow(row,'Type of paper')).strip()
       workEtpye = str(find_funRow(row,'Type of paper')).strip()


    workF1_parts = []
    for column in ["Internal consistency (Cronbach's alpha)", 'Structural Validity (Factor structure)', 'Convergent (External validity)', 'Time-efficiency','True Positive','True Negative','False Positive','False Negative','Sensitivity','Specificity','Accuracy']:
      value = find_funRow(row,column)
      if not pd.isna(value) and str(value).strip().upper() != 'N\A':
         workF1_parts.append(column+': \n'+str(value))
    workF1 = '\n\n'.join(workF1_parts)
    workF = re.sub(r'\bN/A\b', '', workF1, flags=re.IGNORECASE)
    workG1 = ''
    workG2 = ''
    workG3 = ''
    yworkAA = find_funRow(row,'Ease of administration')
    if not is_na(yworkAA):
       AA_list = yworkAA.split('\n\n')
       workG2_list = []
       workG3_list = []
       for item in AA_list:
          result = any(substring in item.lower() for substring in ['training', 'Training'])
          if result:
             workG3_list.append(item+'\n')
          else :
             workG2_list.append(item+'\n')
       if len(workG2_list) > 0:
          workG2 = 'Ease of uses'+':\n'+ '\n'.join(workG2_list) + '\n\n'
       if len(workG3_list) > 0:
          workG3 = 'Training'+':\n'+ '\n'.join(workG3_list) + '\n\n'
    workG4 = ''
    workH = ''
    yworkAC = find_funRow(row,'Other advantages and disadvantages of scales')
    if not is_na(yworkAC):
       AC_list = yworkAC.split('\n\n')
       workG4_list = []
       workH_list = []
       for item in AC_list:
          result = not any(substring in item.lower() for substring in ['previous evidence','Previous Evidence','previous Evidence','Previous evidence'])
          if result:
             resultReliability = any(substring in item.lower() for substring in ['interrater reliability','inter-rater reliability','inter rater reliability','test-retest reliability','test retest reliability','divergent validity'])
             if resultReliability:
              workG4_list.append(item+'\n')
             else :
              workH_list.append(item+'\n')
       if len(workG4_list) > 0:
          workG4 = 'Inter-rater reliability'+':\n'+ '\n'.join(workG4_list) + '\n'
       if len(workH_list) > 0:
         workH = '' + '\n'.join(workH_list) + '\n'
        
    yworkX = find_funRow(row,'Ability to address needs')
    workG5 = ''
    workG6 = ''
    workXEvidence = ''
    if is_na(yworkX):
      workXEvidence = 'N/A' 
    if not is_na(yworkX):
       X_list = yworkX.split('\n\n')  
       workG5_list = []
       workG6_list = []
       workG8_list = []
       for item in X_list: 
          result = any(substring in item.lower() for substring in ['sensitivity to change','sensitivity to changes','sensitive to change','sensitive to changes','sensitvities to changes','sensitivities to change','sensitivity of change','sensitivity of changes'])
          resultmixed = any(substring in item.lower() for substring in ['no', 'mixed', 'negative', 'potential diagnostic overshadowing','limit','limited','unable'])
          if resultmixed: 
             workXEvidence = workXEvidence + '\n' + item
          if result:
             workG5_list.append(item)
          else :
             workG6_list.append(item)
       if len(workG5_list) > 0:
          workG5 = 'Sensitivity to changes'+':\n'+ '\n'.join(workG5_list) + '\n\n'  
       if len(workG6_list) > 0:
          workG6 = 'Ability to address needs'+':\n'+ '\n'.join(workG6_list) + '\n\n'
    workG8 = ''
    yworkY = find_funRow(row,'Cost-effectiveness')
    if not is_na(yworkY):
       workG8 = 'Cost-effectiveness'+':\n'+yworkY+'\n\n'

    workG9 = ''
    yworkAB = find_funRow(row,'Symptom differentiations')
    if not is_na(yworkAB):
       workG9 = 'Symptom differentiations'+':\n'+yworkAB+'\n\n'
   
    yworkAT = find_funRow(row,'Other anxiety-related descriptive/correlational outcomes')
    workG_AT = ''
    if not is_na(yworkAT):
       workG_AT = 'ATData'+':\n'+yworkAT+'\n\n'
    workG = workG1 + workG2 + workG3 + workG4 + workG5 +  workG6 + workG8 + workG9 + workG_AT
    yworkJ = str(find_funRow(row,'Relevant Target')).strip()
    countRelevantTarget= Data[Data[find_funRowName(row,'Relevant Target')].apply(lambda x: str(x).strip()) == yworkJ].shape[0]

    yworkG = str(find_funRow(row,'Country/Region')).strip()
    workAC = find_funRow(row,'Sample size')
    workSize = ''
    if not is_na(workAC):
      if is_number(workAC):
        workSize = int(workAC)
      else:
         workSize = 0
    else:
       workSize = '' 
    if workXEvidence == '':
       workXEvidence = 'Evidence for'
    extracted_data = [workA, workB, workC, workD, workE, workF, workG, workH, workXEvidence] 
    new_data.append(extracted_data)
    workFI_two = ''
    workI_two = ''
    if not is_na(workI):
       workFI_two = workB+':\n'+workI
       workI_two = workI
    else:
       workFI_two = workB+':\n'
    
    new_data_two.append([workA,workFI_two,count,workA,workI_two])
    new_data_fruo.append([yworkJ,countRelevantTarget])
    new_data_five.append([yworkG,workB,workB])
    new_data_six.append([workB,workAC,workSize])
    new_data_eight.append([workB,workEtpye])

new_df = pd.DataFrame(new_data,columns = ['Tools', 'Evidence (paper/reference)', 'Country/region of publication','Year of publication','Type of publication','Intrinsic characteristics','clinical characteristics','user experience','Evidence against'])
new_df_count = pd.DataFrame(new_data_two,columns = ['Tools','Adaptation of tool','Frequency of uses','Informant','Whether adapted'])
df_unique = new_df_count.groupby('Tools').agg({'Adaptation of tool': lambda x:  '\n\n'.join(str(item) for item in x), 'Frequency of uses': 'first','Informant': lambda x: get_last_part(x.iloc[0]),'Whether adapted': lambda x: 0 if len(''.join(str(item) for item in x))==0 else 1}).reset_index()
new_df_fruo = pd.DataFrame(new_data_fruo,columns = ['Relevant Target','Frequency of uses'])
df_unique_fruo = new_df_fruo.groupby('Relevant Target').agg({'Frequency of uses': 'first'}).reset_index()
new_df_five = pd.DataFrame(new_data_five,columns = ['Country/Region','Paper (reference)','Number of publication per location'])
df_unique_five = new_df_five.groupby('Country/Region').agg({
    'Paper (reference)': lambda x: '\n\n'.join(sorted(set(x), key=x.tolist().index)),
    'Number of publication per location': lambda x: len(set(x))
}).reset_index()
new_df_six = pd.DataFrame(new_data_six,columns = ['Paper (reference)','Sample size','Included_Sample_Size'])
df_clean = new_df_six[
    new_df_six['Included_Sample_Size'].notna() &
    (new_df_six['Included_Sample_Size'] != '')
]
df_unique_six = df_clean.groupby('Paper (reference)', as_index=False).agg(
        Is_Consistent=('Included_Sample_Size', lambda x: x.nunique() == 1),
        Unified_Value=('Included_Sample_Size', lambda x: x.iloc[0] if x.nunique() == 1 else 0)
    ).query("Is_Consistent == True").drop(columns='Is_Consistent')

selected_columns = [('Paper (reference)', 'Unnamed: 5_level_1'),('Type of paper', 'Unnamed: 3_level_1'), ('Published or Grey?', 'Unnamed: 4_level_1'),('Country/Region', 'Unnamed: 6_level_1'),('Anxiety Tools & Measures','Unnamed: 7_level_1'),('Autism Population','Inclusion/exclusion criteria'),('Autism Population','Sample size'),('Autism Population','Age'),('Autism Population','Gender'),('Autism Population','ASD diagnostic methods and specific diagnosis'),('Autism Population','Comorbid\nDisorders'),('Comparison group ','Group identity '),('Comparison group ','Age'),('Comparison group ','Gender'),('Comparison group ','Sample size'),('Comparison group ','Other sociodemographic variables'),('Subgroups (where subgroup analyses were avaliable)','Sub-population'),('Subgroups (where subgroup analyses were avaliable)','Definition of subgroup'),('Treatment','Unnamed: 44_level_1')] 
selected_columns_new = [('Paper (reference)', ''),('Type of paper', ''), ('Published or Grey?', ''),('Country/Region', ''),('Anxiety Tools & Measures',''),('Autism Population','Inclusion/exclusion criteria'),('Autism Population','Sample size'),('Autism Population','Age'),('Autism Population','Gender'),('Autism Population','ASD diagnostic methods and specific diagnosis'),('Autism Population','Comorbid\nDisorders'),('Comparison group ','Group identity '),('Comparison group ','Age'),('Comparison group ','Gender'),('Comparison group ','Sample size'),('Comparison group ','Other sociodemographic variables'),('Subgroups (where subgroup analyses were avaliable)','Sub-population'),('Subgroups (where subgroup analyses were avaliable)','Definition of subgroup'),('Treatment','')] 

new_df_thress = Data[selected_columns]

new_df.to_excel(outputFileName, index=False)
df_unique.to_excel(outputFileNameTwo,index=False)  
new_df_thress.to_excel(outputFileNameThress,index=True)
df_unique_fruo.to_excel(outputFileNameFour,index=False)  
df_unique_five.to_excel(outputFileNameFive,index=False) 
new_df_six.to_excel(outputFileNameSix,index=False)
df_unique_six.to_excel(outputFileNameSeven,index=False)

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

dfthress_new = pd.read_excel(outputFileNameThress)


dfthress_new = dfthress_new.applymap(lambda x: x.strip() if isinstance(x, str) else x)

grouped = dfthress_new.groupby('Paper (reference)')

wb = load_workbook(outputFileNameThress)
ws = wb.active

red_fill = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')

for name, group in grouped:
    first_row_index = group.index[0]
    first_row = group.iloc[0]
    
    for idx, row in group.iterrows(): 
        if idx == first_row_index:
            continue  
        diff_series = (row != first_row) & (row.notna()) & (first_row.notna())
        excel_row_idx = int(idx) + 2 
        for col_idx, is_diff in enumerate(diff_series):
            if is_diff:
                cell = ws.cell(row=excel_row_idx, column=col_idx + 1)
                cell.fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
wb.save(outputFileNameThress)

wbdb = load_workbook(outputFileNameEight)
wsdb = wbdb.active
name_to_type = {item[0]: item[1] for item in new_data_eight}

for row_num in range(3, wsdb.max_row + 1):
    cell_value = wsdb.cell(row=row_num, column=1).value
    if cell_value:
      if cell_value in name_to_type:
         wsdb.cell(row=row_num, column=2).value = name_to_type[cell_value]

wbdb.save(outputFileNameEight)
print('outputFile over')
