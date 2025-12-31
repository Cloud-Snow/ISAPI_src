using System.Collections.Specialized;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>Represents a control that is displayed for a policy on the Edit Information Management Policy page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class CustomSettingsControl : UserControl, IPostBackDataHandler
{
	/// <summary>Gets or sets the list the policy is set to.</summary>
	/// <returns>The list the policy is set to.</returns>
	public abstract SPList List { get; set; }

	/// <summary>Gets or sets the content type the policy is set to.</summary>
	/// <returns>The content type.</returns>
	public abstract SPContentType ContentType { get; set; }

	/// <summary>Gets or sets the custom data sent from the control to the policy.</summary>
	/// <returns>A string containing custom data.</returns>
	public abstract string CustomData { get; set; }

	/// <summary>Processes postback data for an ASP.NET server control.</summary>
	/// <returns>true if the server control's state changes as a result of the post back; otherwise, false.</returns>
	/// <param name="postDataKey"> The key identifier for the control.</param>
	/// <param name="values"> The collection of all incoming name values.</param>
	public abstract bool LoadPostData(string postDataKey, NameValueCollection values);

	/// <summary>Signals the server control to notify the ASP.NET application that the state of the control has changed.</summary>
	public abstract void RaisePostDataChangedEvent();

	/// <summary>Creates a new <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.CustomSettingsControl" /> object.</summary>
	protected CustomSettingsControl()
	{
	}
}
