using System;
using System.Globalization;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Word.Server.Service;

internal static class Helper
{
	internal static SPAdministrationLink GetManageLink(Guid serviceAppId)
	{
		return new SPAdministrationLink(string.Format(CultureInfo.CurrentCulture, "/_admin/WordServerManage.aspx?id={0:N}", new object[1] { serviceAppId }));
	}

	internal static SPAdministrationLink GetPropertiesLink(Guid serviceAppId)
	{
		return new SPAdministrationLink(string.Format(CultureInfo.CurrentCulture, "/_admin/WordServerProperties.aspx?id={0:N}", new object[1] { serviceAppId }));
	}

	internal static SPAdministrationLink GetCreateLink()
	{
		return new SPAdministrationLink("/_admin/WordServerCreate.aspx");
	}
}
