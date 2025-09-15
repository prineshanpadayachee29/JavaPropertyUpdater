import datetime
import os
import openpyxl
import pandas as pd
import re

# Define the directory to search for the Excel file
excel_directory = r''

# Find all Excel files in the directory
excel_files = [file for file in os.listdir(excel_directory) if file.endswith('.xlsx')]

if len(excel_files) == 0:
    print("No Excel file found in the specified directory.")
elif len(excel_files) > 1:
    print("Multiple Excel files found in the directory. Please ensure only one Excel file is present.")
else:
    excel_file = os.path.join(excel_directory, excel_files[0])

    # Read the Excel file
    dataframe = pd.read_excel(excel_file)

    # Get the values from the first column (directory) and remove spacing
    folder_names = [re.sub(r'\s', '', str(folder_name)) for folder_name in dataframe.iloc[:, 0].values]

    # Get the values from the second column (corresponding data)
    data_values = dataframe.iloc[:, 1].values

    # Get the values from the third column (comments)
    comments = dataframe.iloc[:, 2].values

    # Extract the name of the Excel file without the extension
    excel_file_name = os.path.splitext(os.path.basename(excel_file))[0]

    # Define the base directory to search
    base_directory = r''

    # Recursive folder search function for matching folders
    def search_folder(folder_name, directory, found_directories):
        normalized_folder_name = re.sub(r'\W+', '', folder_name.strip()).lower()
        for root, dirs, files in os.walk(directory):
            for dir_name in dirs:
                normalized_dir_name = re.sub(r'\W+', '', dir_name.strip()).lower()
                if normalized_dir_name == normalized_folder_name:
                    # Found a matching folder
                    folder_path = os.path.join(root, dir_name)
                    if folder_path not in found_directories:
                        found_directories.add(folder_path)

    # Recursive file search function for application.properties
    def search_file(file_name, directory, found_files):
        for root, dirs, files in os.walk(directory):
            for file in files:
                if file.lower() == file_name:
                    # Found a matching file
                    file_path = os.path.join(root, file)
                    found_files.add(file_path)
    
    # Function to remove spaces before and after "=" in each line
    def remove_spaces_around_equal_sign(file_path):
        with open(file_path, 'r') as file:
            content = file.readlines()

        # Remove spaces before and after "=" in each line
        content = [line.replace(" =", "=").replace("= ", "=") for line in content]

        with open(file_path, 'w') as file:
            file.writelines(content)

    # Set to store found directories
    found_directories = set()

    # List to store the results for each directory
    results = []

    # Check if all folder names have matching directories
    all_folders_found = True
    for folder_name in folder_names:
        found_directories.clear()
        search_folder(folder_name, base_directory, found_directories)
        matching_directories = set()
        for directory in found_directories:
            search_folder(excel_file_name, directory, matching_directories)
        if not matching_directories:
            print(f"No service named: {folder_name}")
            all_folders_found = False

    # If any folder name did not have matching directories, stop the program
    if not all_folders_found:
        print("Please check the folder names in the Excel file and ensure they have matching subdirectories.")
    else:
        # Iterate over all folder names, data values, and comments
        for folder_name, data_value, comment in zip(folder_names, data_values, comments):
            found_directories.clear()  # Clear the set for each folder_name
            search_folder(folder_name, base_directory, found_directories)

            # Search one level deeper for matching folders with the name of the Excel file
            matching_directories = set()
            for directory in found_directories:
                search_folder(excel_file_name, directory, matching_directories)

            # Loop through the matching directories and process the adjacent column data
            for directory in sorted(list(matching_directories), key=lambda x: x.lower()):
                # Path of application.properties file within the directory
                app_properties_path = os.path.join(directory, 'application.properties')

                # Check if the application.properties file exists
                if os.path.exists(app_properties_path):
                    # Read the contents of the application.properties file
                    with open(app_properties_path, 'r') as file:
                        content = file.readlines()

                    # Split the data_value into lines
                    lines = [line.strip() for line in data_value.split('\n')]

                    missing_prop = []  # List to store missing values
                    different_value = []  # List to store different values
                    prop_to_delete = []  # List to store values to be deleted

                    # Check if the comment contains the specified words
                    if any(word in comment.lower() for word in ['remove', 'removed', 'delete', 'deleted']):
                        # Search for matching key-value pairs in the application.properties file
                        for line in lines:
                            if "=" in line:
                                key, value = line.split("=", 1)
                                key = key.strip()
                                value = value.strip()
                                for prop_line in content:
                                    if re.match(rf"{key}\s*=.*", prop_line):
                                        prop_key, prop_value = prop_line.split("=", 1)
                                        if value == prop_value.strip():
                                            prop_to_delete.append(f"{line}")

                    else:
                        # Perform the regular check for missing and different values
                        for line in lines:
                            # Check for the presence of "=" in the line
                            if "=" in line:
                                # Split the line into key and value
                                key, value = line.split("=", 1)

                                # Remove leading/trailing whitespaces
                                key = key.strip()
                                value = value.strip()

                                # Check if the key is present in the application.properties file
                                key_found = False
                                for i, prop_line in enumerate(content):
                                    if re.match(rf"{key}\s*=.*", prop_line):
                                        key_found = True
                                        prop_key, prop_value = prop_line.split("=", 1)
                                        if value != prop_value.strip():
                                            # Update the line with different value in the content list
                                            content[i] = f"{key}={value}\n"
                                            different_value.append(f"{line}")

                                # Check if the key is not found in the application.properties file
                                if not key_found:
                                    # Append the line as missing value to the missing_prop list
                                    missing_prop.append(f"{line}")

                    # Remove values to be deleted from the content list
                    content = [line for line in content if line.strip() not in prop_to_delete]

                    # Append missing values at the bottom of the content list
                    if missing_prop:
                        # Check if the content list is not empty
                        if content:
                            # Append a newline character before the first missing line
                            missing_prop = [f"\n{line}" for line in missing_prop]

                        # Append the missing lines separately with newline characters
                        content.extend(missing_prop)

                    # Write the Modified Config back to the application.properties file
                    with open(app_properties_path, 'w') as file:
                        file.writelines(content)
                    
                    # Remove spaces before and after "=" in the modified application.properties file
                    remove_spaces_around_equal_sign(app_properties_path)

                    if missing_prop or different_value or prop_to_delete:
                        # Add the directory, missing values, different values, and values to be deleted to the results list
                        results.append({'Service': folder_name,
                                        'Missing Properties': '\n'.join(missing_prop),
                                        'Different Values': '\n'.join(different_value),
                                        'Properties to be Deleted': '\n'.join(prop_to_delete),
                                        'Modified Config': '\n'.join(content)})

        # Create a DataFrame from the results list
        results_df = pd.DataFrame(results)

        # Check if there are any results in the DataFrame
        if not results_df.empty:
            # Create a DataFrame with only "Service" and "Modified Config" columns
            updated_properties_df = results_df[['Service', 'Modified Config']]

            # Save the results to an Excel file with the source file name and timestamp
            now = datetime.datetime.now().strftime("%Y_%m_%d")
            results_filename = f"{excel_file_name}_{now}.xlsx"
            results_file = os.path.join(
                excel_directory,
                r'',
                results_filename
            )

            # Try to save the results to the Excel file with error handling
            try:
                results_df = results_df.drop(columns=['Modified Config'])
                results_df.to_excel(results_file, index=False, sheet_name='changes')
                # Save the updated properties DataFrame to a new sheet named "updated properties"
                with pd.ExcelWriter(results_file, mode='a', engine='openpyxl') as writer:
                    updated_properties_df.to_excel(writer, index=False, sheet_name='updated properties')
                print(f"Results saved to {results_file}")

            except Exception as e:
                print(f"Error occurred while saving results: {e}")
                print("The property updates have been applied successfully, but the results could not be saved to the Excel file.")
        else:
            print("No results to save.")