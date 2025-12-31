using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Ensures that all <see cref="T:Microsoft.SharePoint.WebControls.OWSForm" /> server controls are contained within an &lt;OWSForm&gt; tag.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class has been deprecated.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class OWSControl : SPControl
{
	private OWSForm m_parentOWSFrm;

	/// <summary>Gets the parent form for the control. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.OWSForm" /> object that represents the parent form.</returns>
	public OWSForm ParentOWSForm
	{
		get
		{
			if (m_parentOWSFrm != null)
			{
				return m_parentOWSFrm;
			}
			for (Control parent = Parent; parent != null; parent = parent.Parent)
			{
				if (parent is OWSForm)
				{
					m_parentOWSFrm = (OWSForm)parent;
					return m_parentOWSFrm;
				}
			}
			return null;
		}
	}

	/// <summary>Sends the content of the control to the specified HtmlTextWriter object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		using (SPControl.NewSPMonitoredScope("OWSControl Control Render"))
		{
			if (ParentOWSForm == null)
			{
				throw new SPException(SPResource.GetString("InvalidOWSControlUse"));
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.OWSControl" /> class.</summary>
	protected OWSControl()
	{
	}
}
