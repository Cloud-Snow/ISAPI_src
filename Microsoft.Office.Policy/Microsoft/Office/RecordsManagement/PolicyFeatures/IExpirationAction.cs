using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>Represents an interface which you can implement to perform custom actions when items expire.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IExpirationAction
{
	/// <summary>Specifies the code that should run when an item expires.</summary>
	/// <param name="item">The <see cref="T:Microsoft.SharePoint.SPListItem" /> object for this event.</param>
	/// <param name="parametersData">Parameters for this event.</param>
	/// <param name="expiredDate">Date and time of expiration for this item.</param>
	void OnExpiration(SPListItem item, XmlNode parametersData, DateTime expiredDate);
}
