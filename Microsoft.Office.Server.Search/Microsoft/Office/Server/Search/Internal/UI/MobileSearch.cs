using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.MobileControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class MobileSearch : SPMobilePage
{
	protected SPMobileControlContainer SearchBody;

	protected MobileSearchControls SearchControls;

	protected override SPBasePermissions RightsRequired => base.RightsRequired | SPBasePermissions.ViewPages;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		base.ActiveForm.Title = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.MobileSearch_SearchTitle);
		try
		{
			SearchServiceApplicationProxy searchServiceApplicationProxy = Microsoft.Office.Server.Search.Internal.UI.MobileSearchCommon.GetSearchServiceApplicationProxy();
			if (searchServiceApplicationProxy == null)
			{
				return;
			}
		}
		catch (SearchServiceNotFoundException)
		{
			throw new SPException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.MobileSearch_NoSearchServiceProxy));
		}
		SearchControls = new MobileSearchControls();
		SearchControls.Create(SearchBody.Controls);
	}
}
