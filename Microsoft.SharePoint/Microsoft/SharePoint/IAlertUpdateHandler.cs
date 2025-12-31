using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Provides synchronous methods for handling alert updates made through the user interface.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IAlertUpdateHandler
{
	/// <summary>Synchronous Before event that occurs when an alert is modified in the user interface.</summary>
	/// <returns>A Boolean value that can be used to prevent the update or to throw an <see cref="T:Microsoft.SharePoint.SPException" />.</returns>
	/// <param name="a">An <see cref="T:Microsoft.SharePoint.SPAlert" /> object representing the alert.</param>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object representing the Web site.</param>
	/// <param name="newAlert">true if the alert being handled is new; otherwise, false.</param>
	/// <param name="properties">A string containing properties of the alert.</param>
	bool PreUpdate(SPAlert a, SPWeb web, bool newAlert, string properties);

	/// <summary>Asynchronous After event that occurs after an alert has been modified in the user interface. </summary>
	/// <returns>A Boolean value that can be used to prevent the update or to throw an <see cref="T:Microsoft.SharePoint.SPException" />.</returns>
	/// <param name="a">An <see cref="T:Microsoft.SharePoint.SPAlert" /> object representing the alert.</param>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object representing the Web site.</param>
	/// <param name="newAlert">true if the alert being handled is new; otherwise, false</param>
	/// <param name="properties">A string containing properties of the alert.</param>
	bool PostUpdate(SPAlert a, SPWeb web, bool newAlert, string properties);
}
