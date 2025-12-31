using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Enables the content that a class represents to be backed up and restored. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IBackupRestore
{
	/// <summary>Gets or sets a name, for use in a UI, for the content component. </summary>
	/// <returns>A <see cref="T:System.String" /> that names the content component that is represented by the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> object.</returns>
	string Name { get; set; }

	/// <summary>Gets or sets an ID for the content component. </summary>
	/// <returns>A <see cref="T:System.Guid" /> that identifies the content component that is represented by the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> object. </returns>
	Guid Id { get; set; }

	/// <summary>Gets or sets a value that indicates whether the content component that is represented by the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> object can be selected for backup, independently of its parent component, in the Central Administration user interface or some other UI. </summary>
	/// <returns>true if the object can be selected for backup; otherwise, false. </returns>
	bool CanSelectForBackup { get; set; }

	/// <summary>Gets the amount of disk space, in bytes, that is required to store a backup of the content represented by the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> object. </summary>
	/// <returns>An <see cref="T:System.UInt64" /> that represents the size, in bytes, that is needed on the storage device to save the data. </returns>
	ulong DiskSizeRequired { get; }

	/// <summary>Gets or sets a value that indicates whether the content component that is represented by the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> object can be selected for restoration in the Central Administration user interface or some other UI. </summary>
	/// <returns>true if the object can be selected for restoration; otherwise, false. </returns>
	bool CanSelectForRestore { get; set; }

	/// <summary>Gets a value that indicates whether the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> object can be renamed when it is restored. </summary>
	/// <returns>true if renaming is allowed; otherwise, false. </returns>
	bool CanRenameOnRestore { get; }

	/// <summary>Assists in a graceful termination when a user cancels a backup or restore operation. </summary>
	/// <returns>true in all cases. </returns>
	/// <param name="sender">The object that calls <see cref="M:Microsoft.SharePoint.Administration.Backup.IBackupRestore.OnAbort(System.Object,Microsoft.SharePoint.Administration.Backup.SPBackupRestoreInformation)" />. </param>
	/// <param name="args">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreInformation" /> object that contains data about the operation.  </param>
	bool OnAbort(object sender, SPBackupRestoreInformation args);

	/// <summary>Provides preparation processing before a backup. </summary>
	/// <returns>true if successful; otherwise, false. </returns>
	/// <param name="sender">The object that calls <see cref="M:Microsoft.SharePoint.Administration.Backup.IBackupRestore.OnPrepareBackup(System.Object,Microsoft.SharePoint.Administration.Backup.SPBackupInformation)" />.</param>
	/// <param name="args">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupInformation" /> object that contains data about the operation.  </param>
	bool OnPrepareBackup(object sender, SPBackupInformation args);

	/// <summary>Creates and stores the backup copy of the content component. </summary>
	/// <returns>true if successful; otherwise, false.</returns>
	/// <param name="sender">The object that initiated the backup operation. </param>
	/// <param name="args">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupInformation" /> object that contains data about the operation.  </param>
	bool OnBackup(object sender, SPBackupInformation args);

	/// <summary>Provides post backup processing. </summary>
	/// <returns>true if successful; otherwise, false. </returns>
	/// <param name="sender">The object that calls <see cref="M:Microsoft.SharePoint.Administration.Backup.IBackupRestore.OnBackupComplete(System.Object,Microsoft.SharePoint.Administration.Backup.SPBackupInformation)" />.</param>
	/// <param name="args">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupInformation" /> object that contains data about the operation.  </param>
	bool OnBackupComplete(object sender, SPBackupInformation args);

	/// <summary>Adds the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> object and its child <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> objects to the specified backup object. </summary>
	/// <param name="parent">The backup object to which the <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> objects are added.</param>
	void AddBackupObjects(SPBackupRestoreObject parent);

	/// <summary>Provides restore preparation processing. </summary>
	/// <returns>true if successful; otherwise, false. </returns>
	/// <param name="sender">The object that calls <see cref="M:Microsoft.SharePoint.Administration.Backup.IBackupRestore.OnPreRestore(System.Object,Microsoft.SharePoint.Administration.Backup.SPRestoreInformation)" />.</param>
	/// <param name="args">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreInformation" /> object that contains data about the operation.  </param>
	bool OnPreRestore(object sender, SPRestoreInformation args);

	/// <summary>Reads the backed up content and copies it to the target destination of the restore operation.</summary>
	/// <returns>true if successful; otherwise, false. </returns>
	/// <param name="sender">The object that called <see cref="M:Microsoft.SharePoint.Administration.Backup.IBackupRestore.OnRestore(System.Object,Microsoft.SharePoint.Administration.Backup.SPRestoreInformation)" />.</param>
	/// <param name="args">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreInformation" /> object that contains data about the operation.  </param>
	bool OnRestore(object sender, SPRestoreInformation args);

	/// <summary>Provides post restore processing. </summary>
	/// <returns>true if successful; otherwise, false.</returns>
	/// <param name="sender">The object that calls <see cref="M:Microsoft.SharePoint.Administration.Backup.IBackupRestore.OnPostRestore(System.Object,Microsoft.SharePoint.Administration.Backup.SPRestoreInformation)" />. </param>
	/// <param name="args">An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreInformation" /> object that contains data about the operation.  </param>
	bool OnPostRestore(object sender, SPRestoreInformation args);
}
