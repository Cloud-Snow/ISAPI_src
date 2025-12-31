using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "BFC2A2AC-07CD-4D35-AAE1-9BC7D41DA9CE")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FollowedItemData
{
	private IDictionary<string, object> m_props;

	[ClientCallable]
	public IDictionary<string, object> Properties => m_props;

	[ClientCallable]
	public FollowedItemData(IDictionary<string, object> props)
	{
		m_props = props;
	}

	internal static Microsoft.SharePoint.Client.UserProfiles.FollowedItemData ToClient(ClientContext ctx, FollowedItemData data)
	{
		if (data == null)
		{
			return null;
		}
		return new Microsoft.SharePoint.Client.UserProfiles.FollowedItemData(ctx, data.Properties);
	}

	internal static FollowedItemData ToServer(Microsoft.SharePoint.Client.UserProfiles.FollowedItemData data)
	{
		if (data == null)
		{
			return null;
		}
		return new FollowedItemData(data.Properties);
	}
}
