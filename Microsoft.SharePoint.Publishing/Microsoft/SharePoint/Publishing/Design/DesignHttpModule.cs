using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Design;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DesignHttpModule : IHttpModule
{
	internal const string translateHttpHeader = "Translate";

	internal const string translateWebDavHttpValue = "f";

	internal const string masterpageGalleryFolder = "/_catalogs/masterpage/";

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Init(HttpApplication app)
	{
		if (app != null)
		{
			app.PostAuthorizeRequest += PostAuthorizeRequestHandler;
		}
	}

	private void PostAuthorizeRequestHandler(object sender, EventArgs e)
	{
		HttpApplication httpApplication = (HttpApplication)sender;
		HttpContext context = httpApplication.Context;
		HttpRequest request = context.Request;
		if (CommonUtilities.CurrentUri == null || CommonUtilities.CurrentUri.LocalPath == null || (request.HttpMethod != "GET" && request.HttpMethod != "HEAD" && request.HttpMethod != "POST"))
		{
			return;
		}
		string text = request.Headers["Translate"];
		if (text != null && text.Equals("f", StringComparison.OrdinalIgnoreCase))
		{
			return;
		}
		string localPath = CommonUtilities.CurrentUri.LocalPath;
		if ((!localPath.EndsWith(".htm", StringComparison.OrdinalIgnoreCase) && !localPath.EndsWith(".html", StringComparison.OrdinalIgnoreCase) && !localPath.EndsWith(".master", StringComparison.OrdinalIgnoreCase)) || localPath.IndexOf("/_catalogs/masterpage/", StringComparison.OrdinalIgnoreCase) == -1 || !HttpUrlBuilder.TryCreate(CommonUtilities.CurrentUri, out var builder))
		{
			return;
		}
		string text2 = builder.ToString();
		checked
		{
			using SPSite sPSite = new SPSite(text2);
			using SPWeb web = sPSite.OpenWeb(text2);
			if (!localPath.StartsWith(sPSite.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase))
			{
				return;
			}
			localPath = (sPSite.ServerRelativeUrl.EndsWith("/", StringComparison.OrdinalIgnoreCase) ? localPath.Substring(sPSite.ServerRelativeUrl.Length - 1) : localPath.Substring(sPSite.ServerRelativeUrl.Length));
			if (!localPath.StartsWith("/_catalogs/masterpage/", StringComparison.OrdinalIgnoreCase))
			{
				return;
			}
			if (localPath.EndsWith(".master", StringComparison.OrdinalIgnoreCase))
			{
				string text3 = SPContext.Current.Web.ServerRelativeUrl;
				if (text3 != null && text3.EndsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					text3 = text3.Remove(text3.Length - 1);
				}
				DesignUtilities.ShowPreviewWithMaster(string.Format(CultureInfo.InvariantCulture, "{0}{1}", new object[2] { text3, localPath }));
			}
			else
			{
				SPListItem fileAtUrlIfExist = DesignUtilities.GetFileAtUrlIfExist(web, text2);
				SPContentTypeId contentTypeId = fileAtUrlIfExist.ContentTypeId;
				if (contentTypeId.IsChildOf(ContentTypeId.HtmlMasterPage) || contentTypeId.IsChildOf(ContentTypeId.HtmlPageLayout))
				{
					DesignUtilities.ShowPreviewWithStatus(localPath);
				}
			}
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
	}
}
