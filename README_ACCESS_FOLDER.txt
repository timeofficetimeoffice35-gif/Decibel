ACCESS FOLDER SETUP  (exe + data in one folder, no path to type)

Folder layout on the server (example):
  \\STPL-BACKUP\HR-Time Office_Share Folder$\LeaveUploader\
        enroll_sync.exe        <- the exe lives here, every PC runs THIS exe
        Data\                  <- created by the exe by itself (users.json, activity.jsonl, mail_state.json, Backup\, tamper.log)

FIRST TIME (Admin)
 1. Build the exe from enroll_sync.py and copy it into the folder above.
 2. The ADMIN opens the exe FIRST (the first person who signs up becomes the Admin).
    The exe sees that it lies on a network folder, creates Data\ next to itself and links to it. If an older data folder was
    already in use on that PC, its users and records are copied into Data\ once.
 3. Sign up / sign in as Admin. Approve the other users in the Users panel.

EVERY OTHER PC
 1. Open the exe from the access folder (double click).  First time: "Set up this PC?" -> Yes.
    The folder is remembered and a "Leave Uploader" shortcut to this same exe is put on the Desktop.
 2. The user signs in with his own User ID / password. Nothing else to type.
 3. To update the program: replace the exe in the access folder (when nobody has it open). Every PC runs the new one.

PERMISSIONS (ask IT)
 - The folder with the exe: users need Read & Execute only (so nobody can replace the exe).
 - The Data\ folder: users need Modify (the exe writes there).

ENCRYPTED DATA  (enroll_sync.py - this version)
 BUILD: the exe needs the "cryptography" package:   pip install cryptography   then build with PyInstaller as before
        (if a build misses it add   --collect-submodules cryptography ).  WITHOUT the package the program still works, but the data stays readable (older mode).
 - Every file in Data\ (users, activity, mail state, backups) is encrypted with AES-256-GCM. Explorer / Notepad / a copied folder show nothing readable.
   Only the User IDs and the names of requests that wait for approval are visible (in keys.json).
 - The data key is never stored in the clear. keys.json holds one "slot" per user = the key locked with THAT user's own password. Nobody else's password opens it.
 - Sign-in: the password itself opens the key. A wrong password simply cannot open it.
 - New user: Sign up -> the request waits (the user has no access). Admin presses Approve -> the key is sent to that user's own public key.
   At his first sign-in he opens it with his password.
 - Admin resets a password / user changes his password: the slot is locked again with the new password.
 - RECOVERY KEY: shown ONCE (when the data is encrypted for the first time). Write it down. If the Admin forgets the password:
   sign-in page > "Forgot Admin password" > User ID + recovery key + new password. Without the password AND the recovery key the data cannot be opened by anybody.
 - OLDER DATA: when the Admin of the older version signs in once, everything is encrypted. Other users keep their old password
   (it opens their slot once, then their own password locks it). Requests that were waiting stay waiting.
 - Also still active: changed files are refused (last good copy comes back), tamper.log, Backup\ for 30 days.

STILL NOT PROTECTED
 - Deleting or emptying files (anybody with Modify rights on Data\). users.json comes back from its copies; keep a daily backup of the whole Data folder by IT.
   If keys.json and all its copies are deleted, nobody can open the data any more - back it up.
 - A signed-in user holds the data key in the memory of his PC. A technical person who signs in legitimately and writes his own program could read / change data
   with it. This stops everybody who does NOT have a password, and nobody can read the files without signing in.

DAILY E-MAIL = OFF-SITE BACKUP
 The daily Leave Status Report mail now also carries  LeaveUploader_Data_Backup_<date>.zip  (keys.json, keys.json.bak, users.json, users.json.bak,
 mail_state.json and activity.jsonl when it is under 12 MB). The files are encrypted, so the zip is useless without a user password / the recovery key.
 Keep these mails (do not delete them): if the Data folder is ever deleted, unzip the newest one into a new Data folder and everybody signs in as before.
 Not attached when the data folder is not encrypted yet. Needs the daily e-mail to be switched on (Sourcing > Email).

LOCKED FOLDER ON THE SHARE (folder account) - the "folder password"
 Windows has no password for a plain folder. The lock is a Windows ACCOUNT: only that account may enter the folder, and the exe logs in with it by itself.
 1. IT creates a Windows account on the server (e.g. leaveapp) with a password, and gives ONLY that account Modify on the folder
    (e.g. \\10.2.8.199\e\LeaveUploader\Data). The normal users' accounts get NO access, so they cannot even see the folder.
 2. Admin: Sourcing > Login > Users panel: Server folder = that path, Folder account = leaveapp, Password = its password > Save & connect.
    (or the sign-in page > Admin setup, same fields). The exe logs in to the share itself every time; nobody types the folder password.
 3. "Create setup for another PC" carries the folder + the account, so every other PC unlocks the folder without anybody typing it.
 4. You can also build both into the exe: SHARED_DEFAULT (path), SHARE_USER_DEFAULT, SHARE_PASS_DEFAULT near the top of enroll_sync.py.
 IMPORTANT
 - The exe itself must NOT be inside the locked folder: a user whose own account may not enter the folder cannot start a program from it.
   Put the exe in a normal folder (or on each PC) - it opens the locked folder with the account.
 - Windows allows ONE login per server name per PC. If the PC already has a drive (e.g. Z: = \\10.2.8.199\e) connected with the user's own account,
   the folder login fails (error 1219). Write the folder path with the server NAME, not the IP (or the IP if the drive uses the name), or do not map the drive on those PCs.
 - The folder password is stored in the settings / setup file only lightly covered (the exe must be able to read it). An expert can get it out of the exe or setup file.
   That is why the data inside is ALSO encrypted per user (see above) and the setup file must go only to people who may use the program.
