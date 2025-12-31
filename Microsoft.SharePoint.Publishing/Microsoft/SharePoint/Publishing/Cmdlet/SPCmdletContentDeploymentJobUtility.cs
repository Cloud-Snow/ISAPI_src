using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing.Cmdlet;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletContentDeploymentJobUtility
{
	internal static List<SPExportObject> validateScope(string sourceSiteUrl, SPWebPipeBind[] scope)
	{
		List<SPExportObject> list = new List<SPExportObject>();
		using SPSite sPSite = new SPSite(sourceSiteUrl);
		string url = sPSite.Url;
		for (int i = 0; i < scope.Length; i = checked(i + 1))
		{
			using SPWeb sPWeb = scope[i].Read();
			CommonUtilities.ConfirmNotNull(sPWeb, "SPWeb");
			string url2 = sPWeb.Url;
			if (url2.StartsWith(url, StringComparison.OrdinalIgnoreCase))
			{
				SPExportObject sPExportObject = new SPExportObject();
				sPExportObject.Type = SPDeploymentObjectType.Web;
				sPExportObject.Id = sPWeb.ID;
				sPExportObject.IncludeDescendants = SPIncludeDescendants.All;
				sPExportObject.Url = url2;
				list.Add(sPExportObject);
				continue;
			}
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.GetString("CmdletParameterScopeErrorMessage"), new object[2] { url2, url }));
		}
		return list;
	}
}
