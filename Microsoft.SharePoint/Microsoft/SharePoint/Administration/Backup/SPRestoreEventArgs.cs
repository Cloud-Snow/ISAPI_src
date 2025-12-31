using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Provides data for handling an <see cref="T:Microsoft.SharePoint.Administration.SPFarm.ObjectsRestored" /> event. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPRestoreEventArgs : EventArgs
{
	private SPBackupRestoreSettings m_Settings;

	private SPRestoreType m_RestoreType;

	private List<SPBackupRestoreObject> m_RestoreObjects;

	private string m_SiteUrl;

	/// <summary>Gets a value that indicates whether the restoration that raised the <see cref="T:Microsoft.SharePoint.Administration.SPFarm.ObjectsRestored" /> event was of a site collection or a content component larger than a site collection; that is, a farm, Web service, Web application, or content database. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreType" /> that specifies the type of restoration that raised the <see cref="T:Microsoft.SharePoint.Administration.SPFarm.ObjectsRestored" /> event. </returns>
	public SPRestoreType RestoreType => m_RestoreType;

	/// <summary>Gets or sets the URL of the site collection that was restored by the operation that raises the <see cref="T:Microsoft.SharePoint.Administration.SPFarm.ObjectsRestored" /> event.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the site collection that was restored. </returns>
	public string SiteCollectionUrl
	{
		get
		{
			return m_SiteUrl;
		}
		internal set
		{
			m_SiteUrl = value;
		}
	}

	/// <summary>Gets a read only collection of objects that represent restored content components. </summary>
	/// <returns>A <see cref="T:System.Collections.ObjectModel.ReadOnlyCollection" />&lt;<see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreObject" />&gt; collection of objects that represent content components in the Windows SharePoint Services deployment.</returns>
	public ReadOnlyCollection<SPBackupRestoreObject> RestoredObjects => new ReadOnlyCollection<SPBackupRestoreObject>(m_RestoreObjects);

	/// <summary>Gets an object that represents the restore settings that were used by the restore operation that raised the <see cref="T:Microsoft.SharePoint.Administration.SPFarm.ObjectsRestored" /> event.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreSettings" /> object that represents the settings that were used by the restoration operation. </returns>
	public SPBackupRestoreSettings Settings => m_Settings;

	internal SPRestoreEventArgs(SPRestoreType type, SPBackupRestoreSettings settings)
	{
		m_RestoreType = type;
		m_Settings = settings;
		m_RestoreObjects = new List<SPBackupRestoreObject>();
		m_SiteUrl = string.Empty;
	}

	internal void AddItems(IDictionary list)
	{
		IDictionaryEnumerator enumerator = list.GetEnumerator();
		while (enumerator.MoveNext())
		{
			SPBackupRestoreObject sPBackupRestoreObject = (SPBackupRestoreObject)enumerator.Value;
			if (sPBackupRestoreObject.IBackupRestore != null && sPBackupRestoreObject.CanRestoreIgnoreFailure)
			{
				m_RestoreObjects.Add(sPBackupRestoreObject);
			}
		}
	}
}
