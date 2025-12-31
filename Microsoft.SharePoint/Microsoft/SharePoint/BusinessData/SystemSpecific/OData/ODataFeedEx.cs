using Microsoft.Data.OData;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

internal sealed class ODataFeedEx : ODataItemEx
{
	public ODataFeed Feed
	{
		get
		{
			return (ODataFeed)base.ThisItem;
		}
		set
		{
			base.ThisItem = value;
		}
	}

	internal override PayloadKind Kind => PayloadKind.Feed;

	public ODataFeedEx(ODataFeed feed)
		: base(feed)
	{
	}
}
