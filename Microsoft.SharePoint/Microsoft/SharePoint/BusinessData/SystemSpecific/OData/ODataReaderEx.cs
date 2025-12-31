using System.Collections.Generic;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Runtime;
using Microsoft.Data.OData;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

internal static class ODataReaderEx
{
	internal const int MaxDepthForInlineExpansion = 1;

	internal static ODataItemEx GetODataItemEx(ODataReader reader)
	{
		ODataItemEx oDataItemEx = null;
		Stack<ODataItemEx> stack = new Stack<ODataItemEx>();
		Stack<ODataNavigationLink> stack2 = new Stack<ODataNavigationLink>();
		int num = 0;
		while (reader.Read())
		{
			if (num > 2)
			{
				throw new RuntimeException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ODataSystemUtility_ResponseUnsupportedDepth"), new object[1] { 2 }));
			}
			switch (reader.State)
			{
			case ODataReaderState.FeedStart:
			{
				ODataFeed feed2 = (ODataFeed)reader.Item;
				oDataItemEx = new ODataFeedEx(feed2);
				stack.Push(oDataItemEx);
				break;
			}
			case ODataReaderState.FeedEnd:
			{
				ODataFeed feed = (ODataFeed)reader.Item;
				oDataItemEx = stack.Pop();
				((ODataFeedEx)oDataItemEx).Feed = feed;
				if (stack2.Count > 0)
				{
					oDataItemEx.NavigationLink = stack2.Peek();
				}
				if (stack.Count > 0)
				{
					stack.Peek().AddChildItem(oDataItemEx);
				}
				break;
			}
			case ODataReaderState.EntryStart:
			{
				ODataEntry entry2 = (ODataEntry)reader.Item;
				oDataItemEx = new ODataEntryEx(entry2);
				stack.Push(oDataItemEx);
				num++;
				break;
			}
			case ODataReaderState.EntryEnd:
			{
				ODataEntry entry = (ODataEntry)reader.Item;
				oDataItemEx = stack.Pop();
				num--;
				((ODataEntryEx)oDataItemEx).Entry = entry;
				if (stack2.Count > 0)
				{
					oDataItemEx.NavigationLink = stack2.Peek();
				}
				if (stack.Count > 0)
				{
					stack.Peek().AddChildItem(oDataItemEx);
				}
				break;
			}
			case ODataReaderState.NavigationLinkStart:
				stack2.Push((ODataNavigationLink)reader.Item);
				break;
			case ODataReaderState.NavigationLinkEnd:
				stack2.Pop();
				break;
			}
		}
		return oDataItemEx;
	}
}
