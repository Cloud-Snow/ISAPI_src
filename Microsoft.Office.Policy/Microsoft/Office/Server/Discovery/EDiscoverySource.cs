using System;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Discovery;

internal class EDiscoverySource : BaseSource
{
	internal override SPContentTypeId LocationContentTypeId => DlcContentTypeIds.Location;

	internal EDiscoverySource(SPListItem item, Case parentCase, Source parent)
		: base(item, parentCase, parent)
	{
		if (!Case.IsValidFeature(item))
		{
			throw new ArgumentException("item.ParentList");
		}
		if (!item.ContentTypeId.IsChildOf(DlcContentTypeIds.Source))
		{
			throw new ArgumentException("item.ContentTypeId");
		}
	}
}
