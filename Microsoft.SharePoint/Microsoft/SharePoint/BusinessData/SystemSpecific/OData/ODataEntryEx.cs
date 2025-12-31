using System;
using Microsoft.Data.OData;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

internal sealed class ODataEntryEx : ODataItemEx
{
	public ODataEntry Entry
	{
		get
		{
			return (ODataEntry)base.ThisItem;
		}
		set
		{
			base.ThisItem = value;
		}
	}

	internal override PayloadKind Kind => PayloadKind.Entry;

	public ODataEntryEx(ODataEntry entry)
		: base(entry)
	{
	}

	internal ODataItemEx GetChildItem(string navigationLinkTitle)
	{
		foreach (ODataItemEx childItem in base.ChildItems)
		{
			if (string.Compare(navigationLinkTitle, childItem.NavigationLink.Name, StringComparison.Ordinal) == 0)
			{
				return childItem;
			}
		}
		return null;
	}
}
