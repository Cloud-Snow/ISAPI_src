using System;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Provides static methods for running and managing backup and restore operations. </summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPBackupRestoreConsole
{
	private class NativeMethods
	{
		private NativeMethods()
		{
		}

		[DllImport("kernel32", BestFitMapping = false, CharSet = CharSet.Auto)]
		internal static extern int GetDiskFreeSpaceEx(string directoryName, out ulong freeBytesAvailable, out ulong totalNumberOfBytes, out ulong totalNumberOfFreeBytes);
	}

	private static SPBackupRestoreConsole s_Console = new SPBackupRestoreConsole();

	private static SPBackupRestoreConsoleObject s_CurrentlyRunning;

	private static SPBackupRestoreConsoleObjectCollection s_BackupRestoreItems = new SPBackupRestoreConsoleObjectCollection();

	/// <summary>The number of components being backed up or restored in the current operation.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the total number of components in the current backup or restore operation. </returns>
	public static int CurrentTotalItems
	{
		get
		{
			ValidateUser();
			if (s_CurrentlyRunning != null)
			{
				return s_CurrentlyRunning.BackupRestore.TotalBackupRestoreItems;
			}
			return 0;
		}
	}

	/// <summary>The place number, in the sequence of components that are part of the current operation, of the component currently being backed up or restored. </summary>
	/// <returns>A <see cref="T:System.Int32" />, from 1 up to <see cref="P:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsole.CurrentTotalItems" />, that represents the place of the current component in the sequence of components that are being backed up or restored in the current operation. </returns>
	public static int CurrentItem
	{
		get
		{
			ValidateUser();
			if (s_CurrentlyRunning != null)
			{
				return s_CurrentlyRunning.BackupRestore.NumberOfItemsCompleted;
			}
			return 0;
		}
	}

	/// <summary>Gets an object that represents the currently running backup or restore operation. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the current operation. </returns>
	public static SPBackupRestoreConsoleObject CurrentlyRunning
	{
		get
		{
			ValidateUser();
			SPBackupRestoreConsoleObject result = null;
			if (s_CurrentlyRunning != null)
			{
				result = s_CurrentlyRunning;
			}
			return result;
		}
	}

	/// <summary>Gets a value that indicates the current phase of the backup or restore operation.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestorePhaseType" /> that identifies the current stage of the current operation.</returns>
	public static SPBackupRestorePhaseType CurrentPhase
	{
		get
		{
			ValidateUser();
			if (s_CurrentlyRunning != null)
			{
				return s_CurrentlyRunning.BackupRestore.CurrentProcess;
			}
			return SPBackupRestorePhaseType.NotStarted;
		}
	}

	internal static bool IsValidUser
	{
		get
		{
			bool result = false;
			using (SPGlobalAdmin sPGlobalAdmin = new SPGlobalAdmin())
			{
				try
				{
					result = sPGlobalAdmin.IsCurrentUserGlobalAdmin();
				}
				catch
				{
					result = sPGlobalAdmin.IsCurrentUserMachineAdmin();
				}
			}
			return result;
		}
	}

	private SPBackupRestoreConsole()
	{
	}

	/// <summary>Gets (as out parameters) the total disk space on a volume and the amount of that space that is available to the user. </summary>
	/// <returns>0, if the attempt to report disk size fails; otherwise some other <see cref="T:System.Int32" />, meaning that the operation succeeded.</returns>
	/// <param name="dir">A path, possibly a UNC path, on the volume whose space information is needed.</param>
	/// <param name="freeBytesAvailable">When this method returns, contains a <see cref="M:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsole.DiskSize(System.String,System.UInt64@,System.UInt64@)" /> that represents the total bytes available, on the volume where <paramref name="dir" /> is located, to the user in whose context <see cref="M:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsole.DiskSize(System.String,System.UInt64@,System.UInt64@)" /> is called. This parameter is passed uninitialized. </param>
	/// <param name="totalBytes">When this method returns, contains a <see cref="M:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsole.DiskSize(System.String,System.UInt64@,System.UInt64@)" /> that represents total bytes on the volume where <paramref name="dir" /> is located. This parameter is passed uninitialized. </param>
	public static int DiskSize(string dir, out ulong freeBytesAvailable, out ulong totalBytes)
	{
		ValidateUser();
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				DirectoryInfo directoryInfo = new DirectoryInfo(dir);
				if (!directoryInfo.Exists)
				{
					throw new DirectoryNotFoundException();
				}
				ulong totalNumberOfFreeBytes;
				return NativeMethods.GetDiskFreeSpaceEx(dir, out freeBytesAvailable, out totalBytes, out totalNumberOfFreeBytes);
			}
		}
		catch
		{
			throw;
		}
	}

	/// <summary>Gets a list of all backup and restore operations made to (or from) the specified location. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreHistoryList" /> that represents all the backup and restore operations associated with <paramref name="directory" />. </returns>
	/// <param name="directory">The backup directory.</param>
	public static SPBackupRestoreHistoryList GetHistory(string directory)
	{
		ValidateUser();
		SPBackupRestoreHistory sPBackupRestoreHistory = SPBackupRestoreHistoryCollection.Get(directory);
		return sPBackupRestoreHistory.History;
	}

	/// <summary>Gets a list of all backup operations made to the specified location or all restore operations made from the location. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreHistoryList" /> that represents either all the backups or all the restore operations associated with <paramref name="directory" />. </returns>
	/// <param name="directory">The backup directory.</param>
	/// <param name="isBackup">true to list the backup operations; false to list the restore operations. </param>
	public static SPBackupRestoreHistoryList GetHistory(string directory, bool isBackup)
	{
		ValidateUser();
		SPBackupRestoreHistory sPBackupRestoreHistory = SPBackupRestoreHistoryCollection.Get(directory);
		SPBackupRestoreHistoryList history = sPBackupRestoreHistory.History;
		if (history == null)
		{
			return null;
		}
		SPBackupRestoreHistoryList sPBackupRestoreHistoryList = new SPBackupRestoreHistoryList();
		for (int i = 0; i < history.Count; i++)
		{
			if (history[i].IsBackup == isBackup)
			{
				sPBackupRestoreHistoryList.Add(history[i]);
			}
		}
		return sPBackupRestoreHistoryList;
	}

	/// <summary>Gets the root component of the tree of components that are being backed up or restored in the operation that is identified by the specified <see cref="T:System.Guid" />. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> that represents the root backup or restore object. </returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup or restore operation. </param>
	public static SPBackupRestoreObject GetRoot(Guid id)
	{
		ValidateUser();
		SPBackupRestoreObject result = null;
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = s_BackupRestoreItems[id];
		if (sPBackupRestoreConsoleObject != null)
		{
			result = sPBackupRestoreConsoleObject.BackupRestore.BackupRoot;
		}
		return result;
	}

	internal static void Clean()
	{
		if (s_BackupRestoreItems != null)
		{
			DateTime oldest = DateTime.UtcNow.AddHours(-4.0);
			s_BackupRestoreItems.Clean(oldest);
		}
	}

	/// <summary>Gets the amount of disk space needed to backup the entire tree of components in the specified backup operation. </summary>
	/// <returns>A <see cref="T:System.UInt64" /> that represents the space, in bytes, needed on the backup device to store the backed up data.</returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup operation. </param>
	public static ulong DiskSizeRequired(Guid id)
	{
		return DiskSizeRequired(id, configurationOnly: false);
	}

	public static ulong DiskSizeRequired(Guid id, bool configurationOnly)
	{
		ValidateUser();
		ulong result = ulong.MaxValue;
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = Get(id);
		if (sPBackupRestoreConsoleObject.BackupRestore is SPBackup sPBackup)
		{
			result = sPBackup.DiskSizeRequired(configurationOnly);
		}
		return result;
	}

	/// <summary>Gets the amount of disk space needed to backup the specified node (and its children) in the tree of components in the specified backup operation. </summary>
	/// <returns>A <see cref="T:System.UInt64" /> that represents the space, in bytes, needed for the backup operation.</returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup operation. </param>
	/// <param name="node">The <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> that represents the component that would be backed up if the operation identified by <paramref name="id" /> proceeds. </param>
	public static ulong DiskSizeRequired(Guid id, SPBackupRestoreObject node)
	{
		return DiskSizeRequired(id, node, configurationOnly: false);
	}

	public static ulong DiskSizeRequired(Guid id, SPBackupRestoreObject node, bool configurationOnly)
	{
		ValidateUser();
		ulong result = ulong.MaxValue;
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = Get(id);
		if (sPBackupRestoreConsoleObject.BackupRestore is SPBackup sPBackup)
		{
			result = sPBackup.DiskSizeRequired(node, configurationOnly);
		}
		return result;
	}

	/// <summary>Gets the operation (represented by a <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" />) with the specified ID.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> object that represents a backup or restore operation. </returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents a backup or restore operation. </param>
	public static SPBackupRestoreConsoleObject Get(Guid id)
	{
		ValidateUser();
		return s_BackupRestoreItems[id];
	}

	/// <summary>Removes an item from the internal collection of backup and restore operations. </summary>
	/// <returns>true if the operation is removed; otherwise, false. </returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup or restore operation that is removed. </param>
	public static bool Remove(Guid id)
	{
		ValidateUser();
		bool result = true;
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = s_BackupRestoreItems[id];
		if (s_CurrentlyRunning != null && s_CurrentlyRunning.Id.Equals(id) && s_CurrentlyRunning.CurrentPhase != SPBackupRestorePhaseType.Abort && s_CurrentlyRunning.CurrentPhase != SPBackupRestorePhaseType.NotStarted && s_CurrentlyRunning.CurrentPhase != SPBackupRestorePhaseType.Done)
		{
			result = false;
		}
		else if (sPBackupRestoreConsoleObject != null)
		{
			s_BackupRestoreItems.Remove(id);
		}
		return result;
	}

	/// <summary>Sets the specified operation as the current operation. </summary>
	/// <returns>true if the operation succeeds; otherwise, false. </returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup or restore operation. </param>
	public static bool SetActive(Guid id)
	{
		ValidateUser();
		bool result = false;
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = s_BackupRestoreItems[id];
		if (sPBackupRestoreConsoleObject != null)
		{
			_ = sPBackupRestoreConsoleObject.BackupRestore;
			lock (s_Console)
			{
				if (s_CurrentlyRunning == null || s_CurrentlyRunning.BackupRestore.CurrentProcess == SPBackupRestorePhaseType.NotStarted || s_CurrentlyRunning.BackupRestore.CurrentProcess == SPBackupRestorePhaseType.Abort || s_CurrentlyRunning.BackupRestore.CurrentProcess == SPBackupRestorePhaseType.Done)
				{
					s_CurrentlyRunning = sPBackupRestoreConsoleObject;
					result = true;
				}
			}
		}
		return result;
	}

	/// <summary>Specifies that only the specified component and its children will be the backed up or restored. </summary>
	/// <returns>true if the operation succeeds; otherwise, false. </returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup or restore operation. </param>
	/// <param name="item">The <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> that represents the component that is backed up or restored. </param>
	public static bool SetOnlyBackupRestoreItem(Guid id, SPBackupRestoreObject item)
	{
		ValidateUser();
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = s_BackupRestoreItems[id];
		if (sPBackupRestoreConsoleObject != null)
		{
			SPBackupRestore backupRestore = sPBackupRestoreConsoleObject.BackupRestore;
			backupRestore.SetOnlyItem(item);
			return true;
		}
		return false;
	}

	/// <summary>Gets a collection of all the components in the backup or restore operation that require a username and password. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObjectCollection" /> that represents all the components in the backup or restore operation that require a username and password.</returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup or restore operation. </param>
	/// <param name="node">The <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> that represents the component at the root of the tree of components from which the collection that requires authenticated access is drawn. </param>
	public static SPBackupRestoreObjectCollection GetUserNamePasswordList(Guid id, SPBackupRestoreObject node)
	{
		ValidateUser();
		SPBackupRestoreObjectCollection result = null;
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = s_BackupRestoreItems[id];
		if (sPBackupRestoreConsoleObject != null)
		{
			SPBackupRestore backupRestore = sPBackupRestoreConsoleObject.BackupRestore;
			if (backupRestore is SPRestore sPRestore)
			{
				result = sPRestore.GetUserNameList(node);
			}
		}
		return result;
	}

	public static SPBackupRestoreAppNameGroup ReOrderRenameListByAppPool(SPBackupRestoreObjectCollection userNameList)
	{
		SPBackupRestoreAppNameGroup sPBackupRestoreAppNameGroup = new SPBackupRestoreAppNameGroup();
		if (userNameList == null)
		{
			return sPBackupRestoreAppNameGroup;
		}
		foreach (SPBackupRestoreObject userName in userNameList)
		{
			string parameter = userName.Information.GetParameter("ApplicationPoolId");
			sPBackupRestoreAppNameGroup.Add(parameter, userName);
		}
		return sPBackupRestoreAppNameGroup;
	}

	/// <summary>Creates, from the specified component and its children, a collection of restorable components that can be renamed when restored. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObjectCollection" /> that represents the components that can be renamed. </returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup or restore operation. </param>
	/// <param name="node">The <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> that represents the root of the tree of components from which the collection of restorable components that can be renamed is drawn.</param>
	public static SPBackupRestoreObjectCollection GetRestoreRenameList(Guid id, SPBackupRestoreObject node)
	{
		ValidateUser();
		SPBackupRestoreObjectCollection result = null;
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = s_BackupRestoreItems[id];
		if (sPBackupRestoreConsoleObject != null)
		{
			SPBackupRestore backupRestore = sPBackupRestoreConsoleObject.BackupRestore;
			if (backupRestore is SPRestore sPRestore && backupRestore.RestoreMethod == SPRestoreMethodType.New)
			{
				result = sPRestore.GetRenameList(node);
			}
		}
		return result;
	}

	/// <summary>Gets a value that indicates whether a restore operation's method is creating a new copy of the backed up components (in which case the components must be renamed) or is overwriting an existing version. </summary>
	/// <returns>true if the components must be renamed (because restore method is <see cref="F:Microsoft.SharePoint.Administration.Backup.SPRestoreMethodType.New" />); otherwise, false. </returns>
	/// <param name="id">The <see cref="T:System.Guid" /> of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the restore operation.</param>
	public static bool RequiresRename(Guid id)
	{
		ValidateUser();
		bool result = false;
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = s_BackupRestoreItems[id];
		if (sPBackupRestoreConsoleObject != null)
		{
			SPBackupRestore backupRestore = sPBackupRestoreConsoleObject.BackupRestore;
			if (backupRestore.RestoreMethod == SPRestoreMethodType.New)
			{
				result = true;
			}
		}
		return result;
	}

	/// <summary>Gets a value that indicates whether the backup or restore operation uses the Network Service account.</summary>
	/// <returns>true if the Network Service account is used; otherwise, false. </returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup or restore operation. </param>
	public static bool UsingNetworkServices(Guid id)
	{
		ValidateUser();
		bool result = false;
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = s_BackupRestoreItems[id];
		if (sPBackupRestoreConsoleObject != null && sPBackupRestoreConsoleObject.BackupRestore is SPRestore)
		{
			SPBackupRestore backupRestore = sPBackupRestoreConsoleObject.BackupRestore;
			result = backupRestore.UsingNetworkServices;
		}
		else
		{
			SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
			if (local != null)
			{
				result = local.ApplicationPool.CurrentIdentityType != IdentityType.SpecificUser;
			}
		}
		return result;
	}

	/// <summary>Launches a backup or restore operation for the specified component. </summary>
	/// <returns>true if the operation succeeds; otherwise, false. </returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup or restore operation. </param>
	/// <param name="restoreItem">The <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> that represents the component that is backed up or restored. </param>
	public static bool Run(Guid id, SPBackupRestoreObject restoreItem)
	{
		ValidateUser();
		bool flag = false;
		if (s_CurrentlyRunning != null)
		{
			if (!s_CurrentlyRunning.BackupRestore.Id.Equals(id))
			{
				flag = false;
			}
			else
			{
				ValidateSettings(s_CurrentlyRunning.BackupRestore.Settings);
				if (s_CurrentlyRunning.BackupRestore is SPRestore sPRestore && sPRestore.RestoreSettings.RestoreEntireFarm)
				{
					sPRestore.RestoreSettings.RestoreConfigurationDatabaseOnly = true;
					flag = s_CurrentlyRunning.BackupRestore.Run(restoreItem);
					sPRestore.RestoreSettings.RestoreConfigurationDatabaseOnly = false;
					if (!flag)
					{
						goto IL_00ab;
					}
					sPRestore.RestoreId = Guid.NewGuid();
				}
				flag = s_CurrentlyRunning.BackupRestore.Run(restoreItem);
			}
		}
		goto IL_00ab;
		IL_00ab:
		return flag;
	}

	/// <summary>Cancels the backup or restore operation with the specified ID. </summary>
	/// <returns>true if the operation is successfully cancelled; otherwise, false.</returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup or restore operation that is aborted. </param>
	public static bool Abort(Guid id)
	{
		ValidateUser();
		bool result = false;
		if (s_CurrentlyRunning != null && s_CurrentlyRunning.Id.Equals(id))
		{
			result = Abort();
		}
		return result;
	}

	internal static bool Abort()
	{
		bool result = true;
		if (s_CurrentlyRunning != null)
		{
			result = s_CurrentlyRunning.BackupRestore.Abort();
			Guid id = s_CurrentlyRunning.BackupRestore.Id;
			s_CurrentlyRunning = null;
			if (s_BackupRestoreItems.Contains(id))
			{
				s_BackupRestoreItems.Remove(id);
			}
		}
		return result;
	}

	/// <summary>Gets the specified Windows SharePoint Services 3.0 components from the specified backup or restore operation.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObjectCollection" /> that represents all the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> whose names matched <paramref name="item" />.</returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup or restore operation. </param>
	/// <param name="item">The name of a component that can be backed up or restored or a partial name that matches multiple components.</param>
	public static SPBackupRestoreObjectCollection FindItems(Guid id, string item)
	{
		ValidateUser();
		SPBackupRestoreObjectCollection result = null;
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = s_BackupRestoreItems[id];
		if (sPBackupRestoreConsoleObject != null)
		{
			SPBackupRestore backupRestore = sPBackupRestoreConsoleObject.BackupRestore;
			result = backupRestore.FindItems(item);
		}
		return result;
	}

	/// <summary>Gets a tree view of the hierarchy of Windows SharePoint Services 3.0 components in the backup or restore operation down to the level of the content databases.  </summary>
	/// <returns>A <see cref="T:System.Text.StringBuilder" /> that represents a tree view of components. </returns>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject" /> that represents the backup or restore operation. </param>
	/// <param name="format">An object that defines the format of the tree. </param>
	public static StringBuilder FormatTree(Guid id, IBackupRestoreTreeFormatter format)
	{
		ValidateUser();
		StringBuilder result = null;
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = s_BackupRestoreItems[id];
		if (sPBackupRestoreConsoleObject != null)
		{
			SPBackupRestore backupRestore = sPBackupRestoreConsoleObject.BackupRestore;
			result = backupRestore.FormatTree(format);
		}
		return result;
	}

	/// <summary>Creates a backup or restore operation and assigns it an ID. </summary>
	/// <returns>A <see cref="T:System.Guid" /> that identifies the new backup or restore operation.</returns>
	/// <param name="settings">A pattern of settings for a backup or restore operation.</param>
	/// <exception cref="T:System.ArgumentNullException">
	///   <paramref name="settings" /> is null. </exception>
	/// <exception cref="T:Microsoft.SharePoint.SPException">The component is already scheduled for a backup or restore.</exception>
	public static Guid CreateBackupRestore(SPBackupRestoreSettings settings)
	{
		return CreateBackupRestore(settings, showTree: false);
	}

	public static Guid CreateBackupRestore(SPBackupRestoreSettings settings, bool showTree)
	{
		ValidateUser();
		SPBackupRestore sPBackupRestore = null;
		if (settings == null)
		{
			throw new ArgumentNullException("settings");
		}
		SPBackupRestoreHistory history = null;
		if (settings.IsBackup)
		{
			if (!showTree)
			{
				history = SPBackupRestoreHistoryCollection.Get(settings.BackupDevice);
				sPBackupRestore = CreateBackup(settings, history);
			}
			else
			{
				sPBackupRestore = new SPBackup(settings, null, null);
			}
		}
		else
		{
			history = SPBackupRestoreHistoryCollection.Get(settings.BackupDevice);
			sPBackupRestore = CreateRestore(settings as SPRestoreSettings, history);
		}
		SPBackupRestoreConsoleObject sPBackupRestoreConsoleObject = new SPBackupRestoreConsoleObject(sPBackupRestore, history);
		Guid empty = Guid.Empty;
		if (s_BackupRestoreItems.Contains(sPBackupRestoreConsoleObject.Id) && !Remove(sPBackupRestoreConsoleObject.Id))
		{
			throw new SPException(SPResource.GetString("BackupRestoreAlreadyInList"));
		}
		return s_BackupRestoreItems.Add(sPBackupRestoreConsoleObject);
	}

	private static SPBackup CreateBackup(SPBackupRestoreSettings settings, SPBackupRestoreHistory history)
	{
		if (settings.BackupMethod == SPBackupMethodType.Full)
		{
			SPBackupRestoreHistoryList history2 = history.History;
			for (int i = 0; i < history2.Count; i++)
			{
				if (history2[i].IsBackup)
				{
					settings.CurrentDirectoryNumber = history2[i].DirectoryNumber;
					break;
				}
			}
			return new SPBackup(settings, history, null);
		}
		if (settings.BackupMethod == SPBackupMethodType.Differential)
		{
			SPBackupRestoreHistoryList history3 = history.History;
			SPBackupRestoreHistoryObject sPBackupRestoreHistoryObject = null;
			bool flag = false;
			for (int j = 0; j < history3.Count; j++)
			{
				if (flag)
				{
					break;
				}
				sPBackupRestoreHistoryObject = history3[j];
				if (sPBackupRestoreHistoryObject.IsBackup)
				{
					settings.CurrentDirectoryNumber = history3[j].DirectoryNumber;
				}
				if (sPBackupRestoreHistoryObject.IsBackup && sPBackupRestoreHistoryObject.BackupMethod == SPBackupMethodType.Full)
				{
					flag = true;
				}
			}
			if (!flag || sPBackupRestoreHistoryObject == null)
			{
				throw new SPException(SPResource.GetString("FullBackupNotFound"));
			}
			return new SPBackup(settings, history, sPBackupRestoreHistoryObject);
		}
		return new SPBackup(settings, history, null);
	}

	private static SPRestore CreateRestore(SPRestoreSettings settings, SPBackupRestoreHistory history)
	{
		SPRestore sPRestore = null;
		SPBackupRestoreHistoryList history2 = history.History;
		SPBackupRestoreHistoryObject sPBackupRestoreHistoryObject = null;
		SPRestore parent = null;
		bool flag = false;
		for (int i = 0; i < history2.Count; i++)
		{
			if (flag)
			{
				break;
			}
			sPBackupRestoreHistoryObject = history2[i];
			if (!sPBackupRestoreHistoryObject.IsBackup || (!(settings.BackupId == Guid.Empty) && !(settings.BackupId == sPBackupRestoreHistoryObject.SelfId)))
			{
				continue;
			}
			if (sPBackupRestoreHistoryObject.BackupMethod == SPBackupMethodType.Full)
			{
				flag = true;
				break;
			}
			if (sPBackupRestoreHistoryObject.BackupMethod != SPBackupMethodType.Differential)
			{
				continue;
			}
			for (; i < history2.Count; i++)
			{
				if (flag)
				{
					break;
				}
				SPBackupRestoreHistoryObject sPBackupRestoreHistoryObject2 = history2[i];
				if (sPBackupRestoreHistoryObject2.IsBackup && sPBackupRestoreHistoryObject.ParentId.Equals(sPBackupRestoreHistoryObject2.SelfId))
				{
					parent = new SPRestore(settings, history, sPBackupRestoreHistoryObject2, null);
					flag = true;
				}
			}
		}
		if (!flag || sPBackupRestoreHistoryObject == null)
		{
			throw new SPException(SPResource.GetString("FullBackupNotFoundForRestore"));
		}
		sPRestore = new SPRestore(settings, history, sPBackupRestoreHistoryObject, parent);
		sPRestore.Initialize();
		return sPRestore;
	}

	private static void ValidateSettings(SPBackupRestoreSettings settings)
	{
		string backupDevice = settings.BackupDevice;
		if (string.IsNullOrEmpty(backupDevice))
		{
			throw new SPException(SPResource.GetString("InvalidDirectoryName"));
		}
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				DirectoryInfo directoryInfo = new DirectoryInfo(backupDevice);
				if (!directoryInfo.Exists)
				{
					throw new SPException(SPResource.GetString("DirectoryNotFoundExceptionMessage", backupDevice));
				}
				FileInfo[] files = directoryInfo.GetFiles("spbrtoc.xml");
				bool flag = false;
				for (int i = 0; i < files.Length; i++)
				{
					if (files[i].Name.Length != "spbrtoc.xml".Length || !(files[i].Name == "spbrtoc.xml"))
					{
						continue;
					}
					flag = true;
					try
					{
						using (files[i].OpenWrite())
						{
						}
					}
					catch (UnauthorizedAccessException inner)
					{
						throw new UnauthorizedAccessException(SPResource.GetString("BackupAccessDeniedFile", files[i].FullName, Environment.UserDomainName, Environment.UserName), inner);
					}
				}
				if (!flag)
				{
					FileInfo fileInfo = new FileInfo(Path.Combine(directoryInfo.FullName, "spbrtoc.xml"));
					using (fileInfo.OpenWrite())
					{
						return;
					}
				}
			}
		}
		catch
		{
			throw;
		}
	}

	internal static void ValidateUser()
	{
		if (!IsValidUser)
		{
			throw new SPException(SPResource.GetString("AccessDenied"));
		}
	}

	/// <summary>Gets a value that indicates whether the specified database exists on the specified server and can be read by the specified user. </summary>
	/// <returns>true if the database exists and is readable; otherwise, false. </returns>
	/// <param name="server">The server that hosts the database.</param>
	/// <param name="name">The name of the database.</param>
	/// <param name="username">The name of the user.</param>
	/// <param name="password">The password of the user for access to the database.</param>
	public static bool DatabaseExists(string server, string name, string username, string password)
	{
		SPSqlBackupRestoreConnection sPSqlBackupRestoreConnection = new SPSqlBackupRestoreConnection(server, name, username, password);
		try
		{
			sPSqlBackupRestoreConnection.Connect();
			using SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.CommandText = string.Format(CultureInfo.InvariantCulture, "SELECT TOP 1 1 FROM {0}..sysobjects", new object[1] { SqlSession.QuoteIdentifier(name) });
			sqlCommand.Connection = sPSqlBackupRestoreConnection.Connection;
			using SqlDataReader sqlDataReader = sqlCommand.ExecuteReader();
			if (sqlDataReader.Read())
			{
				return true;
			}
		}
		catch (SqlException)
		{
		}
		finally
		{
			sPSqlBackupRestoreConnection.Close();
		}
		return false;
	}
}
