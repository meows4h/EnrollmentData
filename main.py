import os
import pandas as pd
import sys
import configparser

# configure this script using the .ini file
full_config = configparser.ConfigParser()
full_config.read('config.ini')
config = full_config['DEFAULT']  # reading the DEFAULT section
debug = config['Debug']
curr_dir = os.path.dirname(__file__)

if debug == 'False':
    debug = False
if debug:
    print('Debug texts are active.')

# checking for blank input directories
if config['InputDir'] is not None:
    input_path = os.path.join(curr_dir, config['InputDir'],
                              config['InputFile'])
else:
    input_path = os.path.join(curr_dir, config['InputFile'])

if config['OutputDir'] is not None:
    output_path = os.path.join(curr_dir, config['OutputDir'],
                               config['OutputFile'])
else:
    output_path = os.path.join(curr_dir, config['OutputFile'])


def check_dir(directory: str, config):
    '''If the output path already exists, sends a check to the user to make
    sure they do not overwrite their already existing data.'''

    if os.path.exists(directory):
        user_inp = input(f'''File {config['OutputFile']} already exists.
Input "y" to continue & overwrite; "n" to exit.
Input: ''')

        if user_inp == 'y':
            pass
        else:
            sys.exit('\nExiting program.')


def get_sheetname():
    '''Asks the user to input what sheet they wish to process.'''
    user_inp = input('''What sheet are you wanting to process?
i.e. Summer25, Fall25, etc.
Input: ''')
    return user_inp


def get_campus(section):
    '''Returns the most likely campus based on the section number.'''
    campus = 'Corvallis'
    if section < 400:
        campus = 'Corvallis'
    elif 450 <= section <= 469:
        campus = 'Portland'
    elif section < 500:
        campus = 'Ecampus'
    elif section < 600:
        campus = 'Cascades'
    elif section < 700:
        campus = 'Corvallis'
    elif section < 800:
        campus = 'LaGrande'
    elif section < 900:
        campus = 'HMSC'

    return campus


def get_book_idx(data, book, campus):
    '''Grabbing a specific book's index from a set of data. Looks for matching
       course code and campus is applicable.'''
    found = False
    seen_idx = -1

    # look for book until found
    while True:
        try:
            seen_idx = data['Book'].index(book, seen_idx + 1)
        except ValueError:
            break
        else:

            # non campus check
            if course == data['Course'][seen_idx] and campus == '':
                found = True
                break

            # campus check
            elif course == data['Course'][seen_idx] and campus == data['Campus'][seen_idx]:
                found = True
                break

    return found, seen_idx


def add_entry(data, book, course, section, max_enroll, act_enroll, campus):
    '''Adds an entry to the given data that is fed into the function.'''
    data['Book'].append(book)  # add new book entry
    data['Course'].append(course)  # add associated course
    data['Sections'].append([section])  # add list of sections
    data['Max Enrollment'].append(max_enroll)  # add max enrollment number
    data['Current Enrollment'].append(act_enroll)  # add current enrollment
    if campus != '':
        data['Campus'].append(campus)  # add campus if campus is passed in


def add_data(data, book, course, section, max_enroll, act_enroll, campus):
    '''Adds data to an existing entry within the data fed into the function.'''
    if book not in data['Book']:
        add_entry(data, book, course, section, max_enroll, act_enroll, campus)

    # if book has been seen
    else:
        # checking for matching book and course combinations
        found, index = get_book_idx(data, book, campus)

        if found:
            if section not in data['Sections'][index]:
                data['Sections'][index].append(section)
                data['Max Enrollment'][index] += max_enroll
                data['Current Enrollment'][index] += act_enroll

        else:
            add_entry(data, book, course, section, max_enroll,
                      act_enroll, campus)


# getting the sheetname
process_sheet = get_sheetname()

# read the data into the script
data = pd.read_excel(input_path, sheet_name=process_sheet)

# check the output directory
check_dir(output_path, config)

# format data output for output excel sheet
output_data = {'Book': [],
               'Course': [],
               'Sections': [],
               'Max Enrollment': [],
               'Current Enrollment': []}

campus_data = {'Book': [],
               'Course': [],
               'Campus': [],
               'Sections': [],
               'Max Enrollment': [],
               'Current Enrollment': []}

# looking across the whole input spreadsheet
for idx, row in data.iterrows():

    # intake data -- checking for missing information

    # check for missing book Title or Author
    if pd.isna(row['Title']) or pd.isna(row['Author']):
        if debug:
            print(f'Missing Book Data: {row}')
        continue
    else:
        title = str(row['Title']).title().strip()
        author = str(row['Author']).title().strip()
        book = f'{title} by {author}'

    # check for missing Course or Section numbers
    if pd.isna(row['Course Number'] or pd.isna(row['Section'])):
        if debug:
            print(f'Missing Course Data: {row}')
        continue
    else:
        course = str(row['Course Number']).strip()
        section = str(row['Section']).strip()
        while len(section) < 3:
            section = '0' + section

    # check for missing Enrollment information
    if pd.isna(row['Max Enrollment']) or pd.isna(row['Actual Enrollment']):
        if debug:
            print(f'Missing Enrollment Data: {row}')
        continue
    else:
        max_enroll = int(row['Max Enrollment'])
        act_enroll = int(row['Actual Enrollment'])

    # get the campus string
    campus = get_campus(int(section))

    # add the data to each of the output data frames
    add_data(output_data, book, course, section,
             max_enroll, act_enroll, '')
    add_data(campus_data, book, course, section,
             max_enroll, act_enroll, campus)


def write_to_sheet(data, sheetname, writer):
    '''Writes the given data to the given Excel file directory.'''
    dataframe = pd.DataFrame(data=data)
    dataframe.to_excel(writer, sheet_name=sheetname, startrow=1,
                       header=False, index=False)
    worksheet = writer.sheets[sheetname]
    (max_row, max_col) = dataframe.shape
    column_settings = []
    for header in dataframe.columns:
        column_settings.append({'header': header})

    worksheet.add_table(0, 0, max_row, max_col - 1,
                        {'columns': column_settings})
    worksheet.set_column(0, max_col - 1, 12)


# open an xlsxwriter to be able to format the frame into a table
writer = pd.ExcelWriter(output_path, engine='xlsxwriter')
write_to_sheet(output_data, "non-campus", writer)
write_to_sheet(campus_data, "campus", writer)

writer.close()  # close and output
