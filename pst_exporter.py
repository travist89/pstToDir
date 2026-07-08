import os
import re
import win32com.client
import time

def sanitize_filename(filename):
    if not filename:
        return ""
    sanitized = re.sub(r'[\\/:*?"<>|]', '', filename)
    # The fix: explicitly strip periods and spaces from the ends of the string
    return sanitized.strip(' .')

def process_folder(folder, output_dir, temp_folder, create_email_directories=True, strip_attachments_from_msg=True):
    parent_name = ""
    try:
        parent_name = folder.Parent.Name
    except Exception:
        pass 

    folders_to_skip = {
        "Recoverable Items",
        "DiscoveryHolds",
        "Top of Information Store",
        parent_name 
    }

    if folder.Name in folders_to_skip:
        print(f"Skipping system folder: {folder.Name}")
        return

    current_folder_path = os.path.join(output_dir, sanitize_filename(folder.Name))
    os.makedirs(current_folder_path, exist_ok=True)
    print(f"Processing folder: {folder.Name}")

    email_counter = 1

    if folder.Items.Count > 0:
        for i in range(folder.Items.Count, 0, -1):
            try:
                item = folder.Items.Item(i)
            except Exception as e_access:
                print(f"  - ⚠️  Could not access item at index {i} in folder '{folder.Name}'. Skipping. Error: {e_access}")
                continue

            if item.Class == 43: # 43 corresponds to olMailItem
                try:
                    subject = sanitize_filename(item.Subject)
                    if not subject:
                        subject = "no_subject"
                    
                    if create_email_directories:
                        # --- New File Structure Logic ---
                        base_email_dir_name = subject[:50].strip(' .') # Truncate and strip!
                        email_dir_path = os.path.join(current_folder_path, base_email_dir_name)
                        
                        counter = 1
                        while os.path.exists(email_dir_path):
                            email_dir_name = f"{base_email_dir_name} ({counter})"
                            email_dir_path = os.path.join(current_folder_path, email_dir_name)
                            counter += 1
                        
                        os.makedirs(email_dir_path)

                        msg_filename = f"{os.path.basename(email_dir_path)}.msg"
                        msg_filepath = os.path.join(email_dir_path, msg_filename)
                        attachments_dir = os.path.join(email_dir_path, "attachments")
                    else:
                        msg_filename = f"{subject[:50]}_{email_counter}.msg"
                        msg_filepath = os.path.join(current_folder_path, msg_filename)
                        
                        while os.path.exists(msg_filepath):
                            email_counter += 1
                            msg_filename = f"{subject[:50]}_{email_counter}.msg"
                            msg_filepath = os.path.join(current_folder_path, msg_filename)
                            
                        attachment_folder_name = f"{subject[:50]}_{email_counter}_attachments"
                        attachments_dir = os.path.join(current_folder_path, attachment_folder_name)

                    if item.Attachments.Count > 0:
                        os.makedirs(attachments_dir, exist_ok=True)

                        for attachment in item.Attachments:
                            try:
                                raw_filename = getattr(attachment, 'FileName', '')
                                # Handle edge cases where an embedded object has no filename
                                if not raw_filename:
                                    raw_filename = "untitled_attachment"

                                att_filename = sanitize_filename(raw_filename)
                                att_filepath = os.path.join(attachments_dir, att_filename)

                                # --- Prevent attachment overwrites ---
                                base_name, ext = os.path.splitext(att_filename)
                                att_counter = 1
                                while os.path.exists(att_filepath):
                                    att_filename = f"{base_name} ({att_counter}){ext}"
                                    att_filepath = os.path.join(attachments_dir, att_filename)
                                    att_counter += 1
                                # ------------------------------------------

                                attachment.SaveAsFile(att_filepath)
                                print(f"    - Extracted attachment: {att_filename}")
                            except Exception as e_att:
                                fail_name = getattr(attachment, 'FileName', 'Unknown')
                                print(f"    - ❌ Failed to save attachment '{fail_name}': {e_att}")

                    if temp_folder:
                        try:
                            moved_copy = item.Copy().Move(temp_folder)

                            if strip_attachments_from_msg:
                                if moved_copy.Attachments.Count > 0:
                                    for j in range(moved_copy.Attachments.Count, 0, -1):
                                        try:
                                            moved_copy.Attachments.Item(j).Delete()
                                        except Exception:
                                            pass # Ignore stubborn embedded images/signatures

                            moved_copy.SaveAs(msg_filepath, 3) 
                            moved_copy.Delete()
                            print(f"  - Saved email: {msg_filename}")
                            
                        except Exception as e_copy:
                            # Fallback: If copy/strip/save fails, just save the original item
                            print(f"    - ⚠️ Modification failed, saving original with attachments...")
                            item.SaveAs(msg_filepath, 3)
                            print(f"  - Saved email (fallback): {msg_filename}")
                    
                    else: # Fallback if temp folder creation failed
                        if strip_attachments_from_msg:
                            print("  - ⚠️  Skipping attachment removal due to missing temp folder.")
                        item.SaveAs(msg_filepath, 3)
                        print(f"  - Saved email (with attachments): {msg_filename}")

                    if not create_email_directories:
                        email_counter += 1

                    time.sleep(0.05)

                except Exception as e_item:
                    subject_for_error = "Unknown Subject"
                    try:
                        subject_for_error = item.Subject
                    except:
                        pass
                    print(f"  - ❌ Failed to process an email ('{subject_for_error}'): {e_item}")

    for subfolder in folder.Folders:
        process_folder(subfolder, output_dir, temp_folder, create_email_directories, strip_attachments_from_msg)


def find_folder_by_name(start_folder, target_name):
    """Recursively searches for a folder with a specific name (case-insensitive)."""
    if start_folder.Name.lower() == target_name.lower():
        return start_folder
    
    for subfolder in start_folder.Folders:
        found_folder = find_folder_by_name(subfolder, target_name)
        if found_folder:
            return found_folder
            
    return None

def export_pst_to_files(pst_path, output_dir, profile_name=None, target_folder_name=None, create_email_directories=True, strip_attachments_from_msg=True):
    """
    Main function to open the PST in Outlook and start the export process.
    """
    output_dir_abs = os.path.abspath(output_dir)

    outlook_app = None
    pst_store = None
    namespace = None
    temp_folder = None
    try:
        was_outlook_running = False
        try:
            print("Attempting to connect to a running instance of Outlook...")
            outlook_app = win32com.client.GetActiveObject("Outlook.Application")
            print("Successfully connected to running Outlook instance.")
            was_outlook_running = True
        except Exception:
            print("No running instance of Outlook found. Attempting to launch a new instance...")
            try:
                outlook_app = win32com.client.DispatchEx("Outlook.Application")
                print("Successfully launched a new Outlook instance.")
            except Exception as e:
                print("❌ Failed to both connect to and launch Outlook.")
                raise e
        
        print("Getting MAPI namespace...")
        namespace = outlook_app.GetNamespace("MAPI")
        print("MAPI namespace acquired.")

        if profile_name and not was_outlook_running:
            print(f"Logging on to Outlook profile: {profile_name}")
            namespace.Logon(profile_name, None, False, False)
            print("Logon successful.")

        try:
            inbox = namespace.GetDefaultFolder(6) # 6 = olFolderInbox
            temp_folder_name = f"PST_Export_Temp_{int(time.time())}"
            temp_folder = inbox.Folders.Add(temp_folder_name)
            print(f"Created temporary folder: {temp_folder_name}")
        except Exception as e:
            print(f"❌ Warning: Could not create a temporary folder in your Inbox. Export may fail. Reason: {e}")
        
        abs_pst_path = os.path.abspath(pst_path)
        
        initial_stores = {store.DisplayName for store in namespace.Stores}
        namespace.AddStore(abs_pst_path)
        time.sleep(5)
        current_stores = {store.DisplayName for store in namespace.Stores}
        new_store_names = current_stores - initial_stores

        if not new_store_names:
            raise RuntimeError(f"Failed to load the PST store. It might be password-protected, in use, or corrupted.")

        new_store_name = new_store_names.pop()

        for store in namespace.Stores:
            if store.DisplayName == new_store_name:
                pst_store = store
                break
        
        if not pst_store:
            raise RuntimeError(f"Could not find the PST store '{new_store_name}' after adding it.")

        root_folder = pst_store.GetRootFolder()
        print(f"PST file '{new_store_name}' opened successfully in Outlook. Starting extraction...")
        
        if target_folder_name:
            print(f"Searching for the '{target_folder_name}' folder...")
            target_folder = find_folder_by_name(root_folder, target_folder_name)

            if target_folder:
                print(f"Found '{target_folder_name}' folder. Starting processing from this folder...")
                process_folder(target_folder, output_dir_abs, temp_folder, create_email_directories, strip_attachments_from_msg)
            else:
                print(f"❌ WARNING: Could not find a folder named '{target_folder_name}' in the PST file. No emails were exported.")
        else:
            process_folder(root_folder, output_dir_abs, temp_folder, create_email_directories, strip_attachments_from_msg)

    except Exception as e:
        print(f"❌ An error occurred: {e}")
        print("Please ensure Microsoft Outlook is installed and that the target PST file is not corrupted.")
    finally:
        if pst_store and namespace:
            try:
                print("Removing PST store from Outlook profile...")
                namespace.RemoveStore(pst_store.GetRootFolder())
                print("Cleanup complete.")
            except Exception as e:
                print(f"❌ Warning: Could not remove the PST store from Outlook. You may need to remove it manually: {e}")

        if temp_folder:
            try:
                print("Deleting temporary folder...")
                temp_folder.Delete()
                print("Temporary folder deleted.")
            except Exception as e:
                print(f"❌ Warning: Could not delete temporary folder '{temp_folder.Name}'. You may need to remove it from Outlook manually.")
        
        if profile_name and namespace and not was_outlook_running:
            try:
                namespace.Logoff()
            except Exception:
                pass
        
        pst_store = None
        namespace = None
        outlook_app = None


if __name__ == "__main__":
    outlook_profile_name = None
    pst_file_path = "example.pst"
    output_directory = "extracted_emails"
    
    # --- Configuration Options ---
    # Set to a specific folder name (e.g., "Applicable") to only export that folder, or None for the entire PST
    target_folder = None 
    
    # Set to True to create a folder for each email, False to group them all in the Outlook folder's directory
    create_email_directories = True 
    
    # Set to True to save space by stripping attachments from the .msg file, False to keep them embedded
    strip_attachments = True 
    # -----------------------------

    if not os.path.exists(pst_file_path):
        print(f"❌ ERROR: PST file not found at '{pst_file_path}'. Please update the path in the script.")
    else:
        export_pst_to_files(
            pst_file_path, output_directory, outlook_profile_name,
            target_folder_name=target_folder, create_email_directories=create_email_directories, 
            strip_attachments_from_msg=strip_attachments
        )
        print("\nExtraction complete.")
