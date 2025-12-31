using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing;

internal class CachedWorkflowTask : CachedListItem, ICachedWorkflowTask, ICachedListItem, ICachedObject, IDisposable, ICacheAble
{
	public bool IsCompleted => (bool)base[SPBuiltInFieldId.Completed];

	public CachedWorkflowTask(SPListItem item, SPListItem alternateItem, NodeTypes nodeType, string id, string parentId, string title, string url, string description, ICachedObjectFactory factory, ref List<FieldMetaData> fieldInfo)
		: base(item, alternateItem, nodeType, id, parentId, new CachedUserResource(null, CultureInfo.InvariantCulture, title), url, new CachedUserResource(null, CultureInfo.InvariantCulture, description), factory, ref fieldInfo)
	{
	}
}
