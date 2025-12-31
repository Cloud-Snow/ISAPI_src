using System.Collections;

namespace Microsoft.Office.Server.UserProfiles;

internal class ServerLinkSorter : IComparer
{
	public int Compare(object a, object b)
	{
		ServerLink serverLink = (ServerLink)a;
		ServerLink serverLink2 = (ServerLink)b;
		if (serverLink.LinkType == serverLink2.LinkType)
		{
			return 0;
		}
		if (serverLink.LinkType > serverLink2.LinkType)
		{
			return 1;
		}
		return -1;
	}
}
