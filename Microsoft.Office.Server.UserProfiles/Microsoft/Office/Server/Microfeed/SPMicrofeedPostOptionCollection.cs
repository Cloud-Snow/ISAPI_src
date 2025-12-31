using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedPostOptionCollection", ServerTypeId = "1BB6D79B-01E1-4B96-B876-A6B3A8BA1658", CollectionChildItemType = typeof(SPMicrofeedPostOptions))]
[Obsolete("This class is for internal use only", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMicrofeedPostOptionCollection : List<SPMicrofeedPostOptions>
{
	[ClientCallable]
	public SPMicrofeedPostOptionCollection()
	{
	}
}
