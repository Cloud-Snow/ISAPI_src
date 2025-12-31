using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SmallBusinessWebsiteDesignBuilderAction : SmallBusinessWebsiteControlBase, IFormDelegateControlSource
{
	void IFormDelegateControlSource.OnFormInit(object objOfInterest)
	{
		ULS.SendTraceTag(1360227u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SmallBusinessWebsiteDesignBuilderAction: OnFormInit invoked.");
		if (!(objOfInterest is Tuple<SPWeb, StateBag> { Item1: var item } tuple))
		{
			ULS.SendTraceTag(1888793u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "objOfInterest was either null or an invalid type in SmallBusinessWebsiteDesignBuilderAction.OnFormInit");
		}
		else if (item != null)
		{
			StateBag item2 = tuple.Item2;
			if (item2 == null)
			{
				ULS.SendTraceTag(1888794u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "ViewState was null in SmallBusinessWebsiteDesignBuilderAction.OnFormInit");
				return;
			}
			item2["__OverrideThemesLocation"] = true;
			item2["__NewThemesLocation"] = "Installed Designs";
			ULS.SendTraceTag(2126272u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ViewState was updated in SmallBusinessWebsiteDesignBuilderAction.OnFormInit");
		}
	}

	void IFormDelegateControlSource.OnFormSave(object objOfInterest)
	{
		ULS.SendTraceTag(1360258u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SmallBusinessWebsiteDesignBuilderAction: OnFormSave invoked.");
		SPWeb web = objOfInterest as SPWeb;
		if (web == null)
		{
			ULS.SendTraceTag(1892835u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SmallBusinessWebsiteDesignBuilderAction: objOfInterest was null or not a SPWeb instance.");
			return;
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(web.Site.ID);
			SPWeb sPWeb = sPSite.OpenWeb(web.ID);
			sPWeb.AlternateCssUrl = string.Empty;
			sPWeb.Update();
		});
	}
}
