using System;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebPartPages;

internal class ServerUrlFieldRenderWorker : SPFieldRenderWorker
{
	public override string RenderField(SchemaFieldInfo fieldInfo, SPListNavigator navigator)
	{
		string serverRelativeUrl = GetServerRelativeUrl(fieldInfo, navigator);
		string hTMLFileType = GetHTMLFileType(fieldInfo, navigator);
		string progId = GetProgId(fieldInfo, navigator);
		Guid uniqueId = GetUniqueId(fieldInfo, navigator);
		if (SPUtility.ImprovedDurableLinksEnabled())
		{
			return SPUtility.GetServerFileRedirectForLinking2(navigator._listItems.List.ParentWeb, serverRelativeUrl, hTMLFileType, progId, uniqueId, bForHtmlRender: true);
		}
		return SPUtility.MapToServerFileRedirect(navigator._listItems.List.ParentWeb, serverRelativeUrl, hTMLFileType, uniqueId, bForHtmlRender: true, -1);
	}
}
