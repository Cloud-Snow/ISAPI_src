using System.Collections.Specialized;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>Represents a control that is displayed for a policy on the farm-wide Configure Information Management Policy page in Central Administration.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class GlobalCustomSettingsControl : UserControl, IPostBackDataHandler
{
	/// <summary>Gets or sets the custom data sent from the control to the policy.</summary>
	/// <returns>A string containing custom data.</returns>
	public abstract string CustomData { get; set; }

	/// <summary>Processes postback data for an ASP.NET server control.</summary>
	/// <returns>true if the server control's state changes as a result of the post back; otherwise, false.</returns>
	/// <param name="postDataKey">The key identifier for the control.</param>
	/// <param name="values">The collection of all incoming name values.</param>
	public abstract bool LoadPostData(string postDataKey, NameValueCollection values);

	/// <summary>Signals the server control to notify the ASP.NET application that the state of the control has changed.</summary>
	public abstract void RaisePostDataChangedEvent();

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.GlobalCustomSettingsControl" /> class.</summary>
	protected GlobalCustomSettingsControl()
	{
	}
}
