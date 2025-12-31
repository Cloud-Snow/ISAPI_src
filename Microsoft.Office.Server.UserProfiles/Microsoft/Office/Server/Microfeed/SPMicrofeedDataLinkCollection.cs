using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedDataLinkCollection", ServerTypeId = "A78AE3CA-BA3F-4844-A8B5-F54736D479E8", CollectionChildItemType = typeof(SPMicrofeedDataLink), ValueObject = true)]
[Obsolete("This class is for internal use only", false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMicrofeedDataLinkCollection : List<SPMicrofeedDataLink>
{
	internal List<SPMicrofeedDataLink> UriDataLinks => Links(SPMicrofeedDataLinkTypes.Uri);

	internal List<SPMicrofeedDataLink> UserDataLinks => Links(SPMicrofeedDataLinkTypes.User);

	internal List<SPMicrofeedDataLink> TagDataLinks => Links(SPMicrofeedDataLinkTypes.Tag);

	[ClientCallable]
	public SPMicrofeedDataLinkCollection()
	{
	}

	public SPMicrofeedDataLinkCollection(List<SPMicrofeedDataLink> dataLinks)
		: base((IEnumerable<SPMicrofeedDataLink>)dataLinks)
	{
	}

	private List<SPMicrofeedDataLink> Links(SPMicrofeedDataLinkTypes type)
	{
		return FindAll((SPMicrofeedDataLink item) => item.DataLinkType == type);
	}

	internal static MicrofeedDataLinkCollection ToClient(SPMicrofeedDataLinkCollection srvrObj)
	{
		MicrofeedDataLinkCollection microfeedDataLinkCollection = new MicrofeedDataLinkCollection();
		if (srvrObj != null)
		{
			foreach (SPMicrofeedDataLink item in srvrObj)
			{
				microfeedDataLinkCollection.Add(SPMicrofeedDataLink.ToClient(item));
			}
		}
		return microfeedDataLinkCollection;
	}

	internal static SPMicrofeedDataLinkCollection ToServer(MicrofeedDataLinkCollection clientObj)
	{
		SPMicrofeedDataLinkCollection sPMicrofeedDataLinkCollection = new SPMicrofeedDataLinkCollection();
		if (clientObj != null)
		{
			foreach (MicrofeedDataLink item in clientObj)
			{
				sPMicrofeedDataLinkCollection.Add(SPMicrofeedDataLink.ToServer(item));
			}
		}
		return sPMicrofeedDataLinkCollection;
	}
}
