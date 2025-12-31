using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides data for the <see cref="T:Microsoft.SharePoint.Administration.SPConfigurationChangeEventHandler" /> event.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPConfigurationChangeEventArgs : EventArgs
{
	private SPFarm m_Farm;

	private Guid m_ObjectId;

	private SPPersistedObjectChangeEvent m_ChangeEvent;

	/// <summary>Gets the GUID identifying the object that changed.</summary>
	/// <returns>A System.Guid identifying the object that changed.</returns>
	public Guid ObjectId => m_ObjectId;

	internal SPFarm Farm => m_Farm;

	public SPPersistedObjectChangeEvent ChangeEvent => m_ChangeEvent;

	internal SPConfigurationChangeEventArgs(SPFarm farm, Guid objectId, SPPersistedObjectChangeEvent changeEvent)
	{
		m_Farm = farm;
		m_ObjectId = objectId;
		m_ChangeEvent = changeEvent;
	}
}
