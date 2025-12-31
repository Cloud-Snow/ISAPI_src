using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a server control for a submit button. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class has been deprecated.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class OWSSubmitButton : OWSControl
{
	private string m_strDisplayName = "";

	private int m_iTabIndex;

	/// <summary>Gets or sets the display name for the submit button.</summary>
	/// <returns>A string that contains the display name.</returns>
	public string DisplayName
	{
		get
		{
			return m_strDisplayName;
		}
		set
		{
			m_strDisplayName = value;
		}
	}

	/// <summary>Gets or sets the tab index for the submit button.</summary>
	/// <returns>A 32-bit integer that specifies the tab index.</returns>
	public int TabIndex
	{
		get
		{
			return m_iTabIndex;
		}
		set
		{
			m_iTabIndex = value;
		}
	}

	/// <summary>Sends the content of the control to the specified HtmlTextWriter object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		using (SPControl.NewSPMonitoredScope("OWSSubmitButton Control Render"))
		{
			output.WriteLine("<input type=\"Submit\" value=\"" + SPHttpUtility.HtmlEncode(DisplayName) + "\" id=\"" + UniqueID + "\" tabindex=\"" + TabIndex + "\" onclick=\"" + SPHttpUtility.NoEncode(base.ParentOWSForm.Name) + ".ValidateAndSubmit(true);\">");
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.OWSSubmitButton" /> class.</summary>
	public OWSSubmitButton()
	{
	}
}
