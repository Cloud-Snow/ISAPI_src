using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebPartPages;

internal class SPUrlEncodeAsUrlRenderWorker : SPFieldRefRenderWorker
{
	public override string RenderField(SchemaFieldInfo fieldInfo, SPListNavigator navigator)
	{
		return SPEncode.UrlEncodeAsUrl(base.RenderField(fieldInfo, navigator));
	}
}
