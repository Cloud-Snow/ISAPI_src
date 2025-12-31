using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Sets the HTTP 301 response code to tell the browser a url has moved.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class UrlRedirector : SPControl
{
	private HttpResponse response = HttpContext.Current.Response;

	private HttpRequest request = HttpContext.Current.Request;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		using (SPControl.NewSPMonitoredScope("UrlRedirector Control Render"))
		{
			SPContext current = SPContext.Current;
			if (current.Item is SPListItem sPListItem && sPListItem.Fields.GetFieldById(SPBuiltInFieldId.URL, bThrowException: false) != null && sPListItem[SPBuiltInFieldId.URL] != null)
			{
				string fieldValue = sPListItem[SPBuiltInFieldId.URL].ToString();
				SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(fieldValue);
				fieldValue = SPHttpUtility.UrlPathDecode(sPFieldUrlValue.Url, allowHashParameter: false);
				SPUtility.Redirect(fieldValue, SPRedirectFlags.Trusted, Context);
			}
			else
			{
				ULS.SendTraceTag(1668036968u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Medium, "UrlRedirector control used on a page without an item with a valid URL property.");
			}
		}
	}

	/// <summary>Initializes a new instance of <see cref="T:Microsoft.SharePoint.WebControls.UrlRedirector" /> class.</summary>
	public UrlRedirector()
	{
	}
}
