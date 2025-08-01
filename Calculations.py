import numpy as np
from bisect import insort
from bisect import bisect_left
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Border, Side, Alignment, Protection, Font
from openpyxl.utils import get_column_letter
from datetime import datetime
from datetime import timedelta
import itertools

def main():
    return True 


#function: to turn a list of lists into 
def create_npArray(array):
    max_row_len = 5
    array_refined = []
    
    for x in array:
        if type(x) is int:
            array_refined.append(x)
        #$
        elif x[0] == "X":
            new_set = []
            for s in range(len(x)):
                new_set.append(0)
            array_refined.append(new_set)
            continue
        else:
            array_refined.append(x)


    int_array = []
    for row in array_refined:
        if type(row)==int:
            result = [0 for x in range(5)]
            result[0]=row
            int_array.append(result)
            continue        
        
        diff = max_row_len - len(row)
        if diff < 0:
            positive_diff = diff * -1
            for x in range(0, positive_diff):
                row.pop()
            result = [int(float(n)) if int(float(n)) == float(n) else float(n)  for n in row]
            int_array.append(result)
        
        else:
            result = [int(float(n)) if int(float(n)) == float(n) else float(n)  for n in row]
            for x in range(0,diff):
                result.append(0)
            int_array.append(result)

    array_np = np.array(int_array, dtype=float)
    array_masked = np.where(array_np == 0, np.nan, array_np)
    return array_masked
#Function1: match lifts with their weights
def match_lift(col, wb_path, lift_sheet, lift_day_col, workout_col, set_col, rep_col):
    """
    -> Checks if Column is empty, if not
    -> Matches nonempty rows containing lift weights with the lift day
    -> returns the lift day and the associated weights
    """
    
    wb = load_workbook(wb_path, data_only=True)
    ws = wb[lift_sheet]
    r1,r2 = 4,132
    
    
    for r in range(r1, r2):
        cell = ws.cell(row=r, column=col)
        if r==r2-1:
            return "N/A"
        if cell.value != None:
            lift_day = ws.cell(row=r-2, column=lift_day_col)
            print(lift_day)
            lift_day_array = lift_day.value.split("_")
            LiftDay = lift_day_array[0]
            start_row = r
            break
    
    lifts = []
    for r in range(start_row, start_row+11):
        cell = ws.cell(row=r, column=col).value
        
        if cell != None:
            #$
            if type(cell) == int:
                lifts.append(cell)
            else:
                set = cell.split(",")
                lifts.append(set)
    
    LIFTS = create_npArray(lifts)
        
    return LiftDay, start_row, LIFTS
#function2: output a data structure containing all lifts and their weights with the dates and lift day as the key
def find_lifts(start_col, stop_point, wb_path, lift_sheet, log_sheet, lift_day_col, workout_col, set_col, rep_col):
    path = wb_path 
    sheet_lift = lift_sheet
    sheet_log = log_sheet
    wb = load_workbook(path, data_only=True)
    ws_lift = wb[sheet_lift]
    ws_log = wb[sheet_log]

    ALL_WORKOUTS = {}
    """for col in ws_lift.iter_cols(min_col=start_col, max_col=ws_lift.max_column):
        dt = col[1].value
        column = col[1].column
        
        
        values = match_lift(column, path, sheet_lift, lift_day_col, workout_col, set_col, rep_col)
        if values != "N/A":
            ALL_WORKOUTS[(dt,values[0])] = values[2]
            

        if dt == stop_point:
            break
    """
    for col in ws_lift.iter_cols(min_col=start_col, max_col=ws_lift.max_column):
        dt = col[1].value
        column = col[1].column

        values = match_lift(column, path, sheet_lift, lift_day_col, workout_col, set_col, rep_col)
        if values != "N/A":
            label = values[0]   # e.g., 'P-A', 'PL-A', 'L-A'
            arr   = values[2]   # numpy array

            if label not in ALL_WORKOUTS:
                ALL_WORKOUTS[label] = {}   # create inner dict for this label

            ALL_WORKOUTS[label][dt] = arr  # {label: {datetime: array}}

        if dt == stop_point:
            break

    
        
    return ALL_WORKOUTS

def lift_performance_locator(wb_path, lift_performance_sheet, ALL_WORKOUTS):
    wb_path = wb_path
    wb = load_workbook(wb_path)
    ws_liftPerformance = wb[lift_performance_sheet]

    for row in ws_liftPerformance.iter_rows(min_row=3, max_row=ws_liftPerformance.max_row):
        lift_days = row[0].value 
        row_num = row[0].row
        if lift_days == "type" or lift_days is None or lift_days not in ALL_WORKOUTS.keys():
            continue

        #starting row for date headers
        start_row = row_num+1
        #starting col for date headers
        print("--------------",lift_days,"--------------")
        dt_lifts = ALL_WORKOUTS[lift_days]
        
        for c in itertools.count(3):
            cell = ws_liftPerformance.cell(row=start_row,column=c)
            if cell.value == None:
                start_col = cell.column
                break
            elif cell.value in dt_lifts.keys():
                return print("Dates Already Present")
                
        
        
        #dict {date:lifts}

        n = 0
        for dt,values in dt_lifts.items():
            print(start_col+n, start_row,dt)
            cell = ws_liftPerformance.cell(row=start_row, column=start_col+n)
            cell.value = dt
            cell.number_format = "MM/DD/YYYY (DDD)"
            cell.fill = PatternFill(fill_type="solid", fgColor="D9D9D9")
            thin_black = Side(border_style="thin", color="000000")
            cell.border = Border(top=thin_black, left=thin_black, right=thin_black, bottom=thin_black)
            n+=1
        
        



    wb.save(wb_path)
    wb.close()
            


    return True






if __name__=="__main__":
    #initialize values
    wb_path = "CUT_TRACKER_copy.xlsx"
    wb = load_workbook(wb_path)
    ws_LIFTS = wb["LIFTS"]
    ws_LOG = wb["LOG"]
    lift_performance_sheet = "LIFT_PERFORMANCE"

    start_point = datetime(month=7, day=26, year=2025) 
    stop_point = datetime(month=8, day=8, year=2025)#will be the current date but this is a testing value

    #where all workouts and associated values are
    lift_day_col = 1
    workout_col = 2
    set_col = 3
    rep_col = 4
    start_col = 5

    ALL_WORKOUTS = find_lifts(start_col, stop_point, wb_path, "LIFTS", "LOG",lift_day_col, workout_col, set_col, rep_col )
    lift_performance_locator(wb_path, lift_performance_sheet, ALL_WORKOUTS)
    


    




    """
    -> Get mean across all rows this is how you do it

    np_int_array_1
    array([[135., 225., 255., 275., 225.],
        [ 75.,  85.,  95.,  95.,   0.],
        [ 12.,  14.,  15.,   0.,   0.],
        [ 15.,  20.,  25.,   0.,   0.],
        [ 30.,  40.,  50.,  50.,   0.],
        [ 95., 135., 155., 165.,   0.],
        [  0.,   0.,   0.,   0.,   0.],
        [  0.,   0.,   0.,   0.,   0.],
        [  0.,   0.,   0.,   0.,   0.]])
    >>> masked_array_1 = np.where(np_int_array_1 == 0, np.nan, np_int_array_1)
    >>> np.nanmean(masked_array_1, axis=1)

    """


