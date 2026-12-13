import excel_reader
# import math
import label_filler
import new_filler


test = excel_reader.import_and_get_data("label_input.xlsx")

new_filler.fill_labels(test)
# print(type(test[10][1]))
# print(test[0])
# print(test[10])
# if not math.isnan(test[10][1]):
#     print("This is a nan")
# else:
#     print("This is NOT a NAN")
# print(len(test))