using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Inserts a navigation bar into a page on a SharePoint site. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Navigation : SPControl
{
	private int m_iLinkBarId;

	/// <summary>Gets or sets the ID for the server control. </summary>
	/// <returns>A 32-bit integer that specifies the ID.</returns>
	public int LinkBarId
	{
		get
		{
			return m_iLinkBarId;
		}
		set
		{
			m_iLinkBarId = value;
		}
	}

	/// <summary>Sends the content of the control to the specified HtmlTextWriter object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		using (SPControl.NewSPMonitoredScope("Navigation Control Render"))
		{
			if (Context != null)
			{
				SPWeb contextWeb = SPControl.GetContextWeb(Context);
				SPRequest request = contextWeb.Request;
				SPStringCallback sPStringCallback = new SPStringCallback();
				request.RenderNavigationBar(contextWeb.Url, LinkBarId, sPStringCallback);
				if (sPStringCallback.StringResult.Length > 0)
				{
					output.Write(sPStringCallback.StringResult);
				}
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.Navigation" /> class.</summary>
	public Navigation()
	{
	}
}
