using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.AppModel;

public class SearchCapabilityChecker : SPCapabilityChecker
{
	public static readonly Guid SearchCapabilityID = new Guid("132084D8-5DA6-4EAB-A636-3ADF44151846");

	public override Guid CapabilityID => SearchCapabilityID;

	public override IEnumerable<SPCapability> GetMissingCustomDependencies(SPWeb hostWeb)
	{
		if (hostWeb == null)
		{
			throw new ArgumentNullException("hostWeb");
		}
		if (!hostWeb.IsRootWeb)
		{
			SPCapability sPCapability = new SPCapability(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AppModel_SearchAppPermissionProvider_DisplayName), SPCapabilityStatus.Disabled, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AppModel_SearchAppPermissionProvider_NonRootWebErrorMessage));
			return new SPCapability[1] { sPCapability };
		}
		return Enumerable.Empty<SPCapability>();
	}
}
