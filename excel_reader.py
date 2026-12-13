import pandas as pd

def import_and_get_data (location):
    # Read file
    input_excel_file = pd.read_excel(location, header=0)
    # print(type(input_excel_file))

    # get last 4 columns
    valid_columns = input_excel_file[input_excel_file.columns[-4:]]
    # valid_data = valid_columns.dropna()

    data_list = []
    # iterate over the rows
    for row in valid_columns.itertuples():
        
        data_list.append(row)


    return data_list


# Read file
# input_excel_file = pd.read_excel("label_input.xlsx", header=0)
# # print(type(input_excel_file))

# # get last 4 columns
# valid_columns = input_excel_file[input_excel_file.columns[-4:]]
# valid_data = valid_columns.dropna()

# data_list = []
# # iterate over the rows
# for row in valid_data.itertuples():
#     data_list.append(row)

# print(data_list[0][1])
# # print(valid_data)