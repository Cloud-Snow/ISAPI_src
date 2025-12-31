using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Discovery;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SourceGroupEventReceiver : SPItemEventReceiver
{
	public override void ItemDeleting(SPItemEventProperties properties)
	{
		base.ItemDeleting(properties);
		if (properties == null || properties.ListItem == null)
		{
			return;
		}
		try
		{
			SourceGroup sourceGroup = new SourceGroup(properties.ListItem);
			if (sourceGroup.BlockDelete)
			{
				ULS.SendTraceTag(631052u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "SourceGroup deletion blocked due to being preserved");
				properties.Status = SPEventReceiverStatus.CancelWithError;
				properties.ErrorMessage = SPUtility.GetLocalizedString("$Resources:dlccore, EDiscoverySourceGroupCannotBeDeleted;", null, properties.ListItem.Web.Language);
			}
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(631053u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Source group deletion threw argument exception");
		}
	}
}
