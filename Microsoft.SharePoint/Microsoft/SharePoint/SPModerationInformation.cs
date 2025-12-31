using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Provides information about the content approval status for an item in a list or a document library. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPModerationInformation
{
	internal const string strModerationStatus = "_ModerationStatus";

	internal const string strModerationComments = "_ModerationComments";

	private SPListItem m_Item;

	/// <summary>Gets or sets a value that specifies the content approval status for an item.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPModerationStatusType" /> value that specifies the status.</returns>
	public SPModerationStatusType Status
	{
		get
		{
			return (SPModerationStatusType)Convert.ToInt32(m_Item["_ModerationStatus"]);
		}
		set
		{
			m_Item["_ModerationStatus"] = (int)value;
		}
	}

	/// <summary>Gets or sets a comment that addresses why the item was approved or rejected. </summary>
	/// <returns>A string that contains the comment.</returns>
	public string Comment
	{
		get
		{
			return (string)m_Item["_ModerationComments"];
		}
		set
		{
			m_Item["_ModerationComments"] = value;
		}
	}

	internal SPModerationInformation(SPListItem item)
	{
		m_Item = item;
	}
}
