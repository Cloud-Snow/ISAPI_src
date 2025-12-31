using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Inserts a connection to a portal site onto the page if a portal site exists. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PortalConnection : SPControl
{
	/// <summary>Sends the content of the control to the specified HtmlTextWriter object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		using (SPControl.NewSPMonitoredScope("PortalConnection Control Render"))
		{
			if (Context != null)
			{
				SPWeb contextWeb = SPControl.GetContextWeb(Context);
				SPRequest request = contextWeb.Request;
				request.GetPortalServerSettings(contextWeb.Url, bGetParentWebInfo: true, out var pbstrPortalUrl, out var pbstrPortalName);
				if (pbstrPortalUrl.Length > 0 && pbstrPortalName.Length > 0)
				{
					output.Write("<a id=\"onetidPortalConn\" href=\"");
					output.Write(SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(pbstrPortalUrl, allowHashParameter: true)));
					output.Write("\"><nobr>");
					SPHttpUtility.HtmlEncode(SPResource.GetString("UpToParentWeb", pbstrPortalName), output);
					output.Write("</nobr></a>");
				}
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.PortalConnection" /> class.</summary>
	public PortalConnection()
	{
	}
}
