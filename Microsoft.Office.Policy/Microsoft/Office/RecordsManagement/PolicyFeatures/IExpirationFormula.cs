using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

/// <summary>Specifies an interface which you can implement to calculate the expiration date for an item.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IExpirationFormula
{
	/// <summary>The code that determines when an item expires.</summary>
	/// <returns>The expiration date of the item.</returns>
	/// <param name="item">The <see cref="T:Microsoft.SharePoint.SPListItem" /> object for which to calculate the expiration date.</param>
	/// <param name="parametersData">The parameters to use in the calculation.</param>
	DateTime? ComputeExpireDate(SPListItem item, XmlNode parametersData);
}
