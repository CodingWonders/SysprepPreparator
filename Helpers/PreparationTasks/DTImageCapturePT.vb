Imports System.ComponentModel
Imports System.IO
Imports Microsoft.Dism
Imports Microsoft.Win32

Namespace Helpers.PreparationTasks

    Public Class DTImageCapturePT
        Inherits PreparationTask

        Protected Friend Overrides Property PTWorkDir As String = "SysprepHotInstall"

        Private WillPrepareBootImage As Boolean = Environment.GetCommandLineArgs().Contains("/dt_capture")

        Private Const DISM_ERR_CANT_UNMOUNT_OPEN_FILE_HANDLES As Integer = -1052638953

        Private ReadOnly GUID_WINDOWS_SETUP_RAMDISK_OPTIONS As New Guid("AE5534E0-A924-466C-B836-758539A3EE3A"),
                         GUID_WINDOWS_BOOTMGR As New Guid("9DEA862C-5CDD-4E70-ACC1-F32B344D4795")

        Private Const DefaultElementDefinition As String = "23000003"

        ''' <summary>
        ''' Gets the information of a given Windows image.
        ''' </summary>
        ''' <param name="ImageFile">The path of the Windows image to get information about</param>
        ''' <returns>A DismImageInfoCollection object containing information about the Windows image</returns>
        Private Function GetImageFileInformation(ImageFile As String) As DismImageInfoCollection
            DynaLog.LogMessage("Getting information about this image file...")
            DynaLog.LogMessage("- Image file: " & ImageFile)

            Dim ImageCollection As DismImageInfoCollection = Nothing

            If Not File.Exists(ImageFile) Then
                DynaLog.LogMessage("Specified image file does not exist. Stopping...")
                Return Nothing
            End If

            Try
                DynaLog.LogMessage("Initializing API...")
                DismApi.Initialize(DismLogLevel.LogErrors)
                DynaLog.LogMessage("Getting image information...")
                ImageCollection = DismApi.GetImageInfo(ImageFile)
            Catch ex As Exception
                DynaLog.LogMessage("Could not grab image information. Error message: " & ex.Message)
            Finally
                Try
                    DynaLog.LogMessage("Attempting to shut down API...")
                    DismApi.Shutdown()
                Catch ex As Exception
                    ' ignore exceptions
                End Try
            End Try

            If ImageCollection IsNot Nothing Then DynaLog.LogMessage("Amount of images obtained: " & ImageCollection.Count)     ' report this info

            Return ImageCollection
        End Function

        ''' <summary>
        ''' Gets the mounted images in the system.
        ''' </summary>
        ''' <returns>A DismMountedImageInfoCollection object containing mounted images</returns>
        Private Function GetMountedImages() As DismMountedImageInfoCollection
            DynaLog.LogMessage("Getting mounted images...")
            Dim MountedImageCollection As DismMountedImageInfoCollection = Nothing

            Try
                DynaLog.LogMessage("Initializing API...")
                DismApi.Initialize(DismLogLevel.LogErrors)
                DynaLog.LogMessage("Getting mounted image information...")
                MountedImageCollection = DismApi.GetMountedImages()
            Catch ex As Exception
                DynaLog.LogMessage("Could not grab mounted image information. Error message: " & ex.Message)
            Finally
                Try
                    DynaLog.LogMessage("Attempting to shut down API...")
                    DismApi.Shutdown()
                Catch ex As Exception
                    ' ignore exceptions
                End Try
            End Try

            Return MountedImageCollection
        End Function

        ''' <summary>
        ''' Mounts a specified Windows image to a specified directory.
        ''' </summary>
        ''' <param name="ImageFile">The path of the Windows image to mount</param>
        ''' <param name="Index">The index of the Windows image to mount</param>
        ''' <param name="MountDir">The directory to mount the Windows image to</param>
        ''' <param name="ReadOnlyMount">(Optional) Whether to perform a read-only mount. Changes will not be saved if readonly is used</param>
        ''' <param name="ProgressOutput">(Optional) A callback for the mount operation</param>
        ''' <returns>True if the mount operation succeeded, False otherwise.</returns>
        ''' <remarks>
        ''' This function will return False:
        ''' <list type="bullet">
        '''     <item>
        '''         If the Windows image does not exist
        '''     </item>
        '''     <item>
        '''         <term>If a bad index is used</term>
        '''         <description>Indexes lower than 1 and those that exceed the total amount of image(s) of <paramref name="ImageFile"/> are treated as bad</description>
        '''     </item>
        '''     <item>
        '''         If the mount directory does not exist and it could not be created
        '''     </item>
        ''' </list>
        ''' </remarks>
        Private Function MountImage(ImageFile As String, Index As Integer, MountDir As String, Optional ReadOnlyMount As Boolean = False, Optional ProgressOutput As DismProgressCallback = Nothing) As Boolean
            DynaLog.LogMessage("Preparing to mount Windows image...")
            DynaLog.LogMessage("- Image file to mount: " & ImageFile)
            DynaLog.LogMessage("- Image index: " & Index)
            DynaLog.LogMessage("- Mount Directory: " & MountDir)
            DynaLog.LogMessage("- Perform read-only mount? " & If(ReadOnlyMount, "Yes", "No"))
            DynaLog.LogMessage("- Is a progress callback defined? " & If(ProgressOutput IsNot Nothing, "Yes", "No"))

            If Not File.Exists(ImageFile) Then
                DynaLog.LogMessage("Image file does not exist. Stopping...")
                Return False
            End If
            If Index < 1 Then Return False      ' For now we'll only check that. Then we can check index count

            If Not Directory.Exists(MountDir) Then
                DynaLog.LogMessage("Mount directory does not exist. Attempting to create it...")
                ' If the mount directory does not exist, we'll try creating it. If we couldn't,
                ' we simply give up.
                Try
                    Directory.CreateDirectory(MountDir)
                Catch ex As Exception
                    DynaLog.LogMessage("Could not create the directory. Error message: " & ex.Message)
                    Return False
                End Try
            End If

            DynaLog.LogMessage("Getting information about this image file...")
            Dim infoCollection As DismImageInfoCollection = GetImageFileInformation(ImageFile)
            If infoCollection Is Nothing OrElse Index > infoCollection.Count Then
                DynaLog.LogMessage("Either we could not grab image information or specified index exceeds image count. Stopping...")
                Return False
            End If

            Dim mounted As Boolean = False

            Try
                DynaLog.LogMessage("Initializing API...")
                DismApi.Initialize(DismLogLevel.LogErrors)
                DynaLog.LogMessage("Mounting Windows image...")
                ' If we haven't defined a callback object for the operation progress, we call
                ' the API without passing it anything. Otherwise, we pass it.
                If ProgressOutput IsNot Nothing Then
                    DismApi.MountImage(ImageFile, MountDir, Index, ReadOnlyMount, progressCallback:=ProgressOutput)
                Else
                    DismApi.MountImage(ImageFile, MountDir, Index, ReadOnlyMount)
                End If

                mounted = True
            Catch ex As Exception
                DynaLog.LogMessage("Could not mount Windows image. Error message: " & ex.Message)
            Finally
                Try
                    DynaLog.LogMessage("Attempting to shut down API...")
                    DismApi.Shutdown()
                Catch ex As Exception
                    ' Ignore exceptions
                End Try
            End Try

            Return mounted
        End Function

        ''' <summary>
        ''' Runs BCDEdit with the provided arguments
        ''' </summary>
        ''' <param name="Arguments">The command-line arguments to pass to the command</param>
        ''' <param name="DontWorryBeHappy">(Optional) Determines whether or not to throw an exception if the process exits with a code different from 0</param>
        ''' <remarks>Arguments need to be passed. Otherwise, BCDEdit will simply return a basic list of entries on the BCD</remarks>
        Private Sub RunBCDConfigurator(Arguments As String, Optional DontWorryBeHappy As Boolean = False)
            DynaLog.LogMessage("Preparing to modify boot configuration data...")
            DynaLog.LogMessage("- Arguments: " & Arguments)
            DynaLog.LogMessage("- Ignore error messages? " & If(DontWorryBeHappy, "Yes", "No"))
            Try
                Dim bcdEditExitCode As Integer = RunProcess(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "system32", "bcdedit.exe"), Arguments, HideWindow:=Not Debugger.IsAttached, Inconditional:=DontWorryBeHappy)

                If bcdEditExitCode <> PROC_SUCCESS Then Throw New Win32Exception(bcdEditExitCode)
            Catch ex As Exception
                Throw
            End Try
        End Sub

        ''' <summary>
        ''' Updates the Boot Configuration Data to boot to the DT PE image.
        ''' </summary>
        ''' <param name="sdiPath">The path of a boot.sdi file used by Windows PE</param>
        ''' <param name="bootImagePath">The path of a Windows PE image</param>
        Private Sub UpdateBcd(sdiPath As String, bootImagePath As String, rollbackImagePath As String)
            Dim targetGuidOutput As String = "",
                targetGuid As String = ""

            ' Configure bootmgr settings
            RunBCDConfigurator("/set {default} bootmenupolicy legacy", True)
            RunBCDConfigurator("/set {current} bootmenupolicy legacy", True)
            RunBCDConfigurator("/set {bootmgr} timeout 3", True)

            ' Configure ramdisk. Creating something that already exists will cause bcdedit to fail,
            ' so we'll first check if the ramdisk entry is already defined; it may have been added
            ' by a previous run of this PT.
            If Not BcdObjectExists(GUID_WINDOWS_SETUP_RAMDISK_OPTIONS) Then RunBCDConfigurator("/create {ramdiskoptions}")
            RunBCDConfigurator("/set {ramdiskoptions} ramdisksdidevice partition=" & Environment.GetEnvironmentVariable("SYSTEMDRIVE"))
            RunBCDConfigurator("/set {ramdiskoptions} ramdisksdipath " & sdiPath.Replace(Path.GetPathRoot(sdiPath), "\"))

            ' Grab BCD entry GUID. For this, we don't use the BCD configurator as we need to parse the output and extract it from there
            Dim bcdeditCreateBcdEntryProc As New Process() With {
                .StartInfo = New ProcessStartInfo() With {
                    .FileName = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "system32", "bcdedit.exe"),
                    .Arguments = String.Format("/create /d {0} /application osloader", Quote & GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.BCD_MainBootEntryName") & Quote),
                    .RedirectStandardOutput = True,
                    .RedirectStandardError = True,
                    .UseShellExecute = False,
                    .CreateNoWindow = Not Debugger.IsAttached,
                    .WindowStyle = If(Debugger.IsAttached, ProcessWindowStyle.Normal, ProcessWindowStyle.Hidden)
                }
            }
            bcdeditCreateBcdEntryProc.Start()
            targetGuidOutput = bcdeditCreateBcdEntryProc.StandardOutput.ReadToEnd()
            bcdeditCreateBcdEntryProc.WaitForExit()

            If bcdeditCreateBcdEntryProc.ExitCode <> 0 Then Throw New Exception("bcdedit finished with exit code " & Hex(bcdeditCreateBcdEntryProc.ExitCode))

            Dim startIndex As Integer = targetGuidOutput.IndexOf("{"),
                endIndex As Integer = targetGuidOutput.LastIndexOf("}")

            targetGuid = targetGuidOutput.Substring(startIndex, endIndex - startIndex + 1)
            DynaLog.LogMessage("Obtained BCD GUID: " & targetGuid)

            ' Update our BCD entry
            Dim osloaderPath As String = If(Environment.GetEnvironmentVariable("FIRMWARE_TYPE") = "UEFI", "\Windows\system32\Boot\winload.efi", "\Windows\system32\winload.exe")
            RunBCDConfigurator(String.Format("/set {0} device ramdisk=[{1}]\{2},{{ramdiskoptions}}", targetGuid, Environment.GetEnvironmentVariable("SYSTEMDRIVE"), bootImagePath.Replace(Path.GetPathRoot(bootImagePath), "")))
            RunBCDConfigurator(String.Format("/set {0} osdevice ramdisk=[{1}]\{2},{{ramdiskoptions}}", targetGuid, Environment.GetEnvironmentVariable("SYSTEMDRIVE"), bootImagePath.Replace(Path.GetPathRoot(bootImagePath), "")))
            RunBCDConfigurator(String.Format("/set {0} path {1}", targetGuid, osloaderPath))
            RunBCDConfigurator(String.Format("/set {0} locale en-US", targetGuid))
            RunBCDConfigurator(String.Format("/set {0} systemroot \Windows", targetGuid))
            RunBCDConfigurator(String.Format("/set {0} detecthal Yes", targetGuid))
            RunBCDConfigurator(String.Format("/set {0} winpe Yes", targetGuid))

            ' Get default BCD object right now before we alter it; we need it for the rollback entry
            CreateWorkingDirForPT(PTWorkDir)
            Dim defaultEntryPath As String = String.Format("BCD00000000\Objects\{{{0}}}\Elements\{1}", GUID_WINDOWS_BOOTMGR.ToString(), DefaultElementDefinition),
                currentEntryInfoFile As String = Path.Combine(BaseWorkDir, PTWorkDir, "current_bcd_entry_guid.txt"),
                defaultCaptureEntryInfoFile As String = Path.Combine(BaseWorkDir, PTWorkDir, "capture_env_entry_guid.txt"),
                rollbackEntryInfoFile As String = Path.Combine(BaseWorkDir, PTWorkDir, "rollback_env_entry_guid.txt"),
                currentBcdGuid As String = ""
            Dim defEntryRk As RegistryKey = Nothing
            Dim currentBcdEntryObtained As Boolean
            Try
                defEntryRk = Registry.LocalMachine.OpenSubKey(defaultEntryPath, False)
                currentBcdGuid = defEntryRk.GetValue("Element")
                File.WriteAllText(currentEntryInfoFile, currentBcdGuid)
                currentBcdEntryObtained = True
            Catch ex As Exception
                DynaLog.LogMessage("Could not get current BCD entry... " & ex.Message)
            Finally
                If defEntryRk IsNot Nothing Then defEntryRk.Close()
            End Try

            Dim bcdGuids As New List(Of String),
                captureEnvironmentGuid As String = targetGuid,
                rollbackGuid As String = ""

            Try
                File.WriteAllText(defaultCaptureEntryInfoFile, captureEnvironmentGuid)
            Catch ex As Exception

            End Try

            targetGuidOutput = ""

            ' Add rollback boot entry
            If currentBcdEntryObtained Then
                DynaLog.LogMessage("Creating rollback entry...")
                bcdeditCreateBcdEntryProc.StartInfo.Arguments = String.Format("/create /d {0} /application osloader", Quote & GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.BCD_RollbackEntryName") & Quote)
                bcdeditCreateBcdEntryProc.Start()
                targetGuidOutput = bcdeditCreateBcdEntryProc.StandardOutput.ReadToEnd()
                bcdeditCreateBcdEntryProc.WaitForExit()

                startIndex = targetGuidOutput.IndexOf("{")
                endIndex = targetGuidOutput.LastIndexOf("}")

                targetGuid = targetGuidOutput.Substring(startIndex, endIndex - startIndex + 1)
                DynaLog.LogMessage("Obtained BCD GUID: " & targetGuid)

                RunBCDConfigurator(String.Format("/set {0} device ramdisk=[{1}]\{2},{{ramdiskoptions}}", targetGuid, Environment.GetEnvironmentVariable("SYSTEMDRIVE"), rollbackImagePath.Replace(Path.GetPathRoot(rollbackImagePath), "")))
                RunBCDConfigurator(String.Format("/set {0} osdevice ramdisk=[{1}]\{2},{{ramdiskoptions}}", targetGuid, Environment.GetEnvironmentVariable("SYSTEMDRIVE"), rollbackImagePath.Replace(Path.GetPathRoot(rollbackImagePath), "")))
                RunBCDConfigurator(String.Format("/set {0} path {1}", targetGuid, osloaderPath))
                RunBCDConfigurator(String.Format("/set {0} locale en-US", targetGuid))
                RunBCDConfigurator(String.Format("/set {0} systemroot \Windows", targetGuid))
                RunBCDConfigurator(String.Format("/set {0} detecthal Yes", targetGuid))
                RunBCDConfigurator(String.Format("/set {0} winpe Yes", targetGuid))

                rollbackGuid = targetGuid
                File.WriteAllText(rollbackEntryInfoFile, rollbackGuid)
            End If

            bcdGuids.AddRange({captureEnvironmentGuid, rollbackGuid, currentBcdGuid})

            ' Modify display order
            RunBCDConfigurator(String.Format("/displayorder {0}", String.Join(" ", bcdGuids.Where(Function(bcdGuid) bcdGuid <> ""))))
            RunBCDConfigurator(String.Format("/default {0}", captureEnvironmentGuid))
        End Sub

        Private Function BcdObjectExists(objectId As Guid) As Boolean
            DynaLog.LogMessage("Determining if BCD boot entry with object ID " & objectId.ToString() & " exists in the system BCD store...")

            Dim bcdEntryCollectionRk As RegistryKey = Nothing
            Dim objectEntryExists As Boolean = False

            Try
                bcdEntryCollectionRk = Registry.LocalMachine.OpenSubKey("BCD00000000\Objects")
                objectEntryExists = bcdEntryCollectionRk.GetSubKeyNames().Any(Function(entry) entry.Equals(String.Format("{{{0}}}", objectId.ToString()), StringComparison.OrdinalIgnoreCase))
            Catch ex As Exception
                DynaLog.LogMessage("Could not get presence of BCD boot entry object. Error message: " & ex.Message)
            Finally
                If bcdEntryCollectionRk IsNot Nothing Then bcdEntryCollectionRk.Close()
            End Try

            DynaLog.LogMessage("Boot entry object exists? " & If(objectEntryExists, "Yes", "No"))
            Return objectEntryExists
        End Function

        ''' <summary>
        ''' Unmounts a specified Windows image.
        ''' </summary>
        ''' <param name="MountDir">The directory the Windows image is mounted on</param>
        ''' <param name="Commit">Whether to save the changes of the Windows image that has been mounted</param>
        ''' <param name="ProgressOutput">(Optional) A callback for the unmount operation</param>
        ''' <param name="RetryUnmountOnFailure">(Optional) Retries an unmount operation on unmount failure if there are open handles of the files in the Windows image</param>
        ''' <returns>True if the unmount operation succeeded, False otherwise.</returns>
        ''' <remarks>
        ''' This function will return False:
        ''' <list type="bullet">
        '''     <item>
        '''         If the mount directory does not exist
        '''     </item>
        '''     <item>
        '''         If the specified mount directory is not in the list of mounted images
        '''     </item>
        ''' </list>
        ''' </remarks>
        Private Function UnmountImage(MountDir As String, Commit As Boolean, Optional ProgressOutput As DismProgressCallback = Nothing, Optional RetryUnmountOnFailure As Boolean = False) As Boolean
            DynaLog.LogMessage("Preparing to unmount Windows image...")
            DynaLog.LogMessage("- Mount Directory: " & MountDir)
            DynaLog.LogMessage("- Commit changes? " & If(Commit, "Yes", "No"))
            DynaLog.LogMessage("- Is a progress callback defined? " & If(ProgressOutput IsNot Nothing, "Yes", "No"))

            If Not Directory.Exists(MountDir) Then
                DynaLog.LogMessage("Mount directory does not exist. Stopping...")
                Return False
            End If

            DynaLog.LogMessage("Getting mounted images to see if the mount directory is there...")
            Dim mountedImages As DismMountedImageInfoCollection = GetMountedImages()
            If mountedImages Is Nothing OrElse mountedImages.FirstOrDefault(Function(mountedImage) mountedImage.MountPath = MountDir) Is Nothing Then
                ' Our image is not in the mounted images list. Don't do anything else
                DynaLog.LogMessage("Either we could not get mounted image information or the mount directory is not in the list. Stopping...")
                Return False
            End If

            Dim unmounted As Boolean = False

            Try
                DynaLog.LogMessage("Initializing API...")
                DismApi.Initialize(DismLogLevel.LogErrors)
                DynaLog.LogMessage("Unmounting Windows image...")
                ' If we haven't defined a callback object for the operation progress, we call
                ' the API without passing it anything. Otherwise, we pass it.
                If ProgressOutput IsNot Nothing Then
                    DismApi.UnmountImage(MountDir, Commit, ProgressOutput)
                Else
                    DismApi.UnmountImage(MountDir, Commit)
                End If
                unmounted = True
            Catch OpenHandleOnUnmountException As DismException When RetryUnmountOnFailure AndAlso OpenHandleOnUnmountException.HResult = DISM_ERR_CANT_UNMOUNT_OPEN_FILE_HANDLES
                ' We keep unmounting the image until it succeeds. The changes have already been committed at this point,
                ' so unmount discarding changes.
                DynaLog.LogMessage("Could not unmount Windows image because there are open handles. Retrying operation until it succeeds...")
                Dim unmountAttempt As Integer = 2       ' it is the second time we do this
                Do Until unmounted
                    ReportSubProcessStatus(String.Format(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message9"), unmountAttempt))
                    Try
                        DismApi.UnmountImage(MountDir, False)
                        unmounted = True
                        DynaLog.LogMessage("The image was unmounted successfully on attempt " & unmountAttempt)
                    Catch ex As Exception
                        DynaLog.LogMessage("Attempt " & unmountAttempt & " failed. Trying again...")
                    End Try
                    unmountAttempt += 1
                Loop
            Catch ex As Exception
                DynaLog.LogMessage("Could not unmount Windows image. Error message: " & ex.Message)
            Finally
                Try
                    DynaLog.LogMessage("Attempting to shut down API...")
                    DismApi.Shutdown()
                Catch ex As Exception
                    ' ignore exceptions
                End Try
            End Try

            Return unmounted
        End Function

        ''' <summary>
        ''' Performs cleanup operations for a specified folder if this Preparation Task fails.
        ''' </summary>
        ''' <param name="folder">The folder to clean up</param>
        Private Sub CleanupOnFailure(folder As String)
            Try
                RemoveRecursive(folder)
            Catch ex As Exception

            End Try
        End Sub

        ''' <summary>
        ''' Prepares a DISMTools PE image to load the image capture script on startup.
        ''' </summary>
        ''' <returns>Whether the operation succeeded</returns>
        Public Overrides Function RunPreparationTask() As PreparationTaskStatus
            If Not WillPrepareBootImage OrElse File.Exists(String.Format("{0}\capture_completed", Environment.GetEnvironmentVariable("SYSTEMDRIVE"))) Then
                DynaLog.LogMessage("The boot image will not be prepared. Stopping...")
                Return PreparationTaskStatus.Skipped
            End If

            ' We'll adapt the HotInstall code:
            ' 1. We copy files (only boot.wim AND boot files for now)
            ' 2. We set bootmgr entries (NOT IN TEST MODE)
            ' 3. We mount the image
            ' 4. We modify it
            ' 5. We unmount it
            ' Afterwards, the system will be restarted with the image capture script opening immediately.
            ' In this mode, we remove the bootmgr entry and exclude the DT.BT folder so it isn't captured.

            Dim sourceFile As String = Path.Combine(Path.GetPathRoot(Application.StartupPath), "sources", "boot.wim"),
                bootSourceFolder As String = String.Format("{0}\{1}", Path.GetPathRoot(sourceFile), "Boot"),
                destinationFolder As String = String.Format("{0}\$DISMTOOLS.~BT", Environment.GetEnvironmentVariable("SYSTEMDRIVE")),
                destinationFile As String = String.Format("{0}\boot.wim", destinationFolder),
                destinationRollbackFile As String = String.Format("{0}\boot_rollback.wim", destinationFolder),
                bootFileDestinationFolder As String = String.Format("{0}\Boot", destinationFolder),
                destinationMountDir As String = String.Format("{0}\$DISMTOOLS.~WS", Environment.GetEnvironmentVariable("SYSTEMDRIVE"))

            If Not File.Exists(sourceFile) Then
                DynaLog.LogMessage("Source file " & sourceFile & " does not exist. Stopping...")
                Return PreparationTaskStatus.Failed
            End If
            If Not Directory.Exists(destinationFolder) Then
                DynaLog.LogMessage("Destination folder does not exist. Attempting to create it...")
                Try
                    Directory.CreateDirectory(destinationFolder)
                Catch ex As Exception
                    DynaLog.LogMessage("Could not create destination folder. Error message: " & ex.Message)
                    Return PreparationTaskStatus.Failed
                End Try
            End If

            Try
                ReportSubProcessStatus(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message1"))
                ReportProgress(0)
                DynaLog.LogMessage("Copying boot image to destination...")
                File.Copy(sourceFile, destinationFile, True)
                ' To make sure we can make changes we'll get file attributes and remove the readonly attribute
                ' in the destination, if present.
                DynaLog.LogMessage("Getting attributes and removing readonly attribute (if present)...")
                Dim attrs As FileAttributes = File.GetAttributes(destinationFile)
                If (attrs And FileAttributes.ReadOnly) = FileAttributes.ReadOnly Then
                    File.SetAttributes(destinationFile, attrs And Not FileAttributes.ReadOnly)
                End If

                DynaLog.LogMessage("Copying boot files to destination...")
                ' To modify the BCD to allow the system to boot to the DT PE, we need to copy the boot files
                ' over to the local disk. Then we call bcdedit as usual. Since we do a recursive copy, we'll
                ' simply call an external method.
                CopyRecursive(bootSourceFolder, bootFileDestinationFolder)
                ReportProgress(5)

                If Not IsInTestMode Then
                    ReportSubProcessStatus(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message2"))
                    DynaLog.LogMessage("Sysprep Preparator is not in test mode. Proceeding with BCD update...")
                    ' Update BCD only when we AREN'T in test mode.
                    UpdateBcd(Path.Combine(bootFileDestinationFolder, "boot.sdi"), destinationFile, destinationRollbackFile)
                End If
                ReportProgress(10)

                DynaLog.LogMessage("Mounting DT PE image...")
                ReportSubProcessStatus(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message3"))
                MountImage(destinationFile, 1, destinationMountDir, False, Sub(progress As DismProgress)
                                                                               If progress.Current > 100 Then Exit Sub
                                                                               ReportProgress(10, 30, progress.Current)
                                                                               ReportSubProcessStatus(String.Format(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message4"), progress.Current))
                                                                           End Sub)
                ' Perform modifications to image
                DynaLog.LogMessage("Allowing the DT PE to load the image capture script automatically...")
                DynaLog.LogMessage("Modifying boot image to load capture script...")
                ModifyImage(destinationMountDir)
                ReportProgress(40)
                ' Unmount the image
                DynaLog.LogMessage("Unmounting DT PE image...")
                ReportSubProcessStatus(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message5"))
                UnmountImage(destinationMountDir, True, Sub(progress As DismProgress)
                                                            If (progress.Current / 2) > 100 Then Exit Sub
                                                            ReportProgress(40, 60, progress.Current / 2)
                                                            ReportSubProcessStatus(String.Format(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message6"), Math.Round((progress.Current / 2), 0)))
                                                        End Sub, True)

                ' Prepare the rollback image
                Try
                    ReportSubProcessStatus("Creating rollback image...")
                    File.Copy(destinationFile, destinationRollbackFile, True)
                    ReportProgress(65)
                    CreateBarylRollbackImage(destinationRollbackFile, destinationMountDir)
                Catch ex As Exception

                End Try
            Catch ex As Exception
                DynaLog.LogMessage("An error occurred while preparing the Windows image. Error message: " & ex.Message)
                DynaLog.LogMessage("Cleaning up files...")
                CleanupOnFailure(destinationFolder)
                Return PreparationTaskStatus.Failed
            End Try

            If Not IsInTestMode Then
                Try
                    File.WriteAllText(String.Format("{0}\capture_completed", Environment.GetEnvironmentVariable("SYSTEMDRIVE")), String.Empty)
                Catch ex As Exception
                    ' Ignore errors
                End Try
            End If
            Return PreparationTaskStatus.Succeeded
        End Function

        ''' <summary>
        ''' Modifies the Windows image mounted to a given mount directory to prepare it for image capture
        ''' </summary>
        ''' <param name="mountDir">The location of the mounted Windows image</param>
        Private Sub ModifyImage(mountDir As String)
            If Not Directory.Exists(mountDir) Then Exit Sub
            Try
                Directory.CreateDirectory(Path.Combine(mountDir, "SysprepPrepTool"))
                If PTWorkDirExists("EssentialDrivers") Then
                    ' Install the scsi adapters we had previously exported.
                    ReportSubProcessStatus(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message7"))
                    Dim scsiAdapterPaths As String() = Directory.GetFiles(Path.Combine(BaseWorkDir, "EssentialDrivers"), "*.inf", SearchOption.AllDirectories)

                    Try
                        DynaLog.LogMessage("Initializing API...")
                        DismApi.Initialize(DismLogLevel.LogErrors)
                        DynaLog.LogMessage("Adding SCSI Adapters/Storage Controllers...")
                        Using session As DismSession = DismApi.OpenOfflineSession(mountDir)
                            For Each scsiAdapterPath In scsiAdapterPaths
                                ReportSubProcessStatus(String.Format(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message8"), Path.GetFileName(scsiAdapterPath)))
                                DynaLog.LogMessage("Installing SCSI adapter/Storage controller driver " & Path.GetFileName(scsiAdapterPath) & " ...")
                                Try
                                    DismApi.AddDriver(session, scsiAdapterPath, True)
                                    DynaLog.LogMessage("Driver " & Path.GetFileName(scsiAdapterPath) & " was added successfully.")
                                Catch ex As Exception
                                    DynaLog.LogMessage("Could not add driver " & Path.GetFileName(scsiAdapterPath) & ".")
                                End Try
                            Next
                        End Using
                    Catch ex As Exception
                        DynaLog.LogMessage("Could not add drivers. Error message: " & ex.Message)
                    Finally
                        Try
                            DynaLog.LogMessage("Attempting to shut down API...")
                            DismApi.Shutdown()
                        Catch ex As Exception

                        End Try
                    End Try
                End If
                Dim rollbackBcdGuidFile As String = Path.Combine(BaseWorkDir, PTWorkDir, "rollback_env_entry_guid.txt")
                If File.Exists(rollbackBcdGuidFile) Then
                    File.Copy(rollbackBcdGuidFile, Path.Combine(mountDir, "SysprepPrepTool", "rollback_env_entry_guid.txt"), True)
                End If
            Catch ex As Exception
                DynaLog.LogMessage("Could not modify image. Error message: " & ex.Message)
            End Try
        End Sub

        Private Sub CreateBarylRollbackImage(SourceRollbackImage As String, RollbackMountDirectory As String)
            DynaLog.LogMessage("Mounting DT PE image...")
            ReportSubProcessStatus(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message3"))
            MountImage(SourceRollbackImage, 1, RollbackMountDirectory, False, Sub(progress As DismProgress)
                                                                                  If progress.Current > 100 Then Exit Sub
                                                                                  ReportProgress(65, 80, progress.Current)
                                                                                  ReportSubProcessStatus(String.Format(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message4"), progress.Current))
                                                                              End Sub)
            ' Perform modifications to image
            DynaLog.LogMessage("Allowing the DT PE to load the image rollback script automatically...")
            DynaLog.LogMessage("Modifying boot image to load rollback script...")

            Dim captureEnvironmentGuidFile As String = Path.Combine(BaseWorkDir, PTWorkDir, "capture_env_entry_guid.txt"),
                currentEnvironmentGuidFile As String = Path.Combine(BaseWorkDir, PTWorkDir, "current_bcd_entry_guid.txt"),
                bootInformationDirectory As String = Path.Combine(RollbackMountDirectory, "bcdinfo"),
                captureEnvironmentDestFile As String = Path.Combine(bootInformationDirectory, "capture_env_entry_guid.txt"),
                currentEnvironmentDestFile As String = Path.Combine(bootInformationDirectory, "current_bcd_entry_guid.txt")

            If File.Exists(captureEnvironmentGuidFile) AndAlso File.Exists(currentEnvironmentGuidFile) Then
                Directory.CreateDirectory(bootInformationDirectory)
                File.Copy(captureEnvironmentGuidFile, captureEnvironmentDestFile)
                File.Copy(currentEnvironmentGuidFile, currentEnvironmentDestFile)
            End If

            ' Make the image invoke the rollback script
            File.WriteAllText(Path.Combine(RollbackMountDirectory, "BarylRollback"), String.Empty)
            File.WriteAllText(Path.Combine(RollbackMountDirectory, "BarylRollback_NoRestart"), String.Empty)

            ' Unmount the image
            DynaLog.LogMessage("Unmounting DT PE image...")
            ReportSubProcessStatus(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message5"))
            UnmountImage(RollbackMountDirectory, True, Sub(progress As DismProgress)
                                                           If (progress.Current / 2) > 100 Then Exit Sub
                                                           ReportProgress(80, 100, progress.Current / 2)
                                                           ReportSubProcessStatus(String.Format(GetValueFromLanguageData("DTImageCapturePT_SubProcessReporting.SPR_Message6"), Math.Round((progress.Current / 2), 0)))
                                                       End Sub, True)
        End Sub
    End Class

End Namespace