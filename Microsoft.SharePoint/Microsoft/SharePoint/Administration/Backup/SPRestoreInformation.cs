using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Provides information about a restore operation that is currently underway or just completed. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPRestoreInformation : SPBackupRestoreInformation
{
	private bool m_HasMore;

	private bool m_ChangeIdOnRename = true;

	private bool m_Initializing = true;

	private IBackupRestore m_RestoreParent;

	private SPRestoreInformation m_RestoreParentInformation;

	/// <summary>Gets an <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> object that represents the parent component of the component that is being restored. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.Backup.IBackupRestore" /> object that represents the parent component of the component that is being restored.</returns>
	public IBackupRestore ParentRestore => m_RestoreParent;

	/// <summary>Gets the parent <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreInformation" /> of this <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreInformation" />. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreInformation" /> that provides restore information for the component (farm, Web service, Web application, or content database) that is the parent of the component whose restore information is represented by this <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreInformation" />. </returns>
	public SPRestoreInformation ParentRestoreInformation => m_RestoreParentInformation;

	public bool Initializing
	{
		get
		{
			return m_Initializing;
		}
		internal set
		{
			m_Initializing = value;
		}
	}

	/// <summary>Gets a value that indicates whether the restore operation has more to restore after it has completed work on the current component it is restoring. </summary>
	/// <returns>true if there is more restoration to do; otherwise, false. </returns>
	public bool HasMoreRestore => m_HasMore;

	/// <summary>Gets the restore method of the operation. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreMethodType" /> that specifies with the restore is an overwrite or a new deployment.</returns>
	public SPRestoreMethodType RestoreMethod => base.BackupRestore.RestoreMethod;

	/// <summary>Gets the name that is given to the component (farm, Web service, Web application, or content database) that is being restored if it is renamed. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the new name for the component. </returns>
	public string NewName => GetParameter("SPNewName");

	/// <summary>Gets a value that indicates whether the component (farm, Web service, Web application, or content database) that is being restored can be renamed. </summary>
	/// <returns>true if the component can be renamed; otherwise, false. </returns>
	public bool CanBeRenamed
	{
		get
		{
			if (!string.IsNullOrEmpty(NewName))
			{
				return !NewName.Equals(base.Self.IBackupRestore.Name);
			}
			return false;
		}
	}

	internal bool ChangeIdOnRename
	{
		get
		{
			return m_ChangeIdOnRename;
		}
		set
		{
			m_ChangeIdOnRename = value;
		}
	}

	public bool WasDifferentialBackupRequested => GetParameterAsBool("SPRequestDifferentialBackup", defaultValue: false);

	internal SPRestoreInformation(SPBackupRestore br, SPBackupRestoreObject self)
		: base(br, self)
	{
	}

	/// <summary>Sets the ID of the parent of the <see cref="P:Microsoft.SharePoint.Administration.Backup. SPBackupRestoreObject.IBackupRestore" /> child of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" /> object that is referenced with the <see cref="P:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreInformation.Self" /> property. </summary>
	/// <param name="parentId">The ID for the parent. </param>
	public void ChangePersistedObjectParentId(Guid parentId)
	{
		SPPersistedObject sPPersistedObject = base.Self.IBackupRestore as SPPersistedObject;
		if (sPPersistedObject != null)
		{
			sPPersistedObject.ParentId = parentId;
		}
	}

	/// <summary>Renames, with <see cref="P:Microsoft.SharePoint.Administration.Backup.SPRestoreInformation.NewName" />, the component that is being restored. </summary>
	public void Rename()
	{
		if (CanBeRenamed)
		{
			SetParameter("SPName", base.Self.IBackupRestore.Name);
			base.Self.IBackupRestore.Name = NewName;
		}
		if (!((SPRestore)base.BackupRestore).RestoreSettings.RestoreEntireFarm)
		{
			if (ChangeIdOnRename)
			{
				base.Self.IBackupRestore.Id = Guid.NewGuid();
			}
			SPPersistedObject sPPersistedObject = base.Self.IBackupRestore as SPPersistedObject;
			if (sPPersistedObject != null)
			{
				sPPersistedObject.InvalidateRowVersion();
			}
		}
	}

	internal void SetHasMoreRestore(bool value)
	{
		m_HasMore = value;
	}

	internal void SetParentRestore(IBackupRestore parent, SPRestoreInformation args)
	{
		m_RestoreParent = parent;
		m_RestoreParentInformation = args;
	}

	public void MergeSPPersistedObjectState(SPPersistedObject liveObject)
	{
		MergeSPPersistedObjectState(base.Self.Id, liveObject);
	}

	internal void MergeSPPersistedObjectState(Guid id, SPPersistedObject liveObject)
	{
		if (liveObject == null)
		{
			throw new ArgumentNullException("liveObject");
		}
		SPPersistedObject sPPersistedObject = base.Self.IBackupRestore as SPPersistedObject;
		if (!(sPPersistedObject == null))
		{
			if (liveObject.GetType().GUID != sPPersistedObject.GetType().GUID)
			{
				throw new NotSupportedException();
			}
			Log(SPBackupRestoreLogSeverity.Verbose, SPResource.GetString("RestoreMerging", liveObject.Id));
			string filename = ReverseFileMapping(string.Concat(id, "STATE.xml"));
			XmlDocument xmlDocument = RetrieveXml(filename);
			liveObject.SetStateXml(xmlDocument.DocumentElement.ChildNodes, isMerge: true, bResolveMissingTypes: false);
		}
	}
}
