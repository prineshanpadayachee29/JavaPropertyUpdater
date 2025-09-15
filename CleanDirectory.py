import os
import glob

directories = [
    # Deployment scope directory
    r'DeploymentScopeDirectory',
    # Formatted scope directory
    r'FormattedScopeDirectory',
    # Results directory
    r'ResultScopeDirectory'
]

# Loop through each directory
for i, directory in enumerate(directories):
    # Get a list of all files and folders in the directory
    contents = glob.glob(os.path.join(directory, '*'))

    # Sort the contents by their modification time in descending order
    contents.sort(key=os.path.getmtime, reverse=True)

    if i == 0:
        # Keep the latest added file for the first directory
        latest_file = contents[0]
        # Delete all files except the latest added file for the first directory
        for file in contents[1:]:
            os.remove(file)
            print(f"Deleted file: {file}")
        print(f"Kept the latest file: {latest_file}")
    # else:
    #     # Delete all files within the second and third directories
    #     for file in contents:
    #         os.remove(file)
    #         print(f"Deleted file: {file}")