using System.Web;
using System.Web.UI.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

internal class SeoBaseControl : WebControl
{
	protected static object GetFieldContents(string fieldName)
	{
		SPContext.Current.GetValueFromPageData(fieldName, out var objValue);
		return objValue;
	}

	protected static string GetCurrentTermPropertyValue(string key)
	{
		return SearchEngineOptimization.GetTaxonomySeoProperty(key);
	}

	protected static string GetHTTPContextValue(string key)
	{
		if (HttpContext.Current.Items.Contains(key))
		{
			return HttpContext.Current.Items[key] as string;
		}
		return null;
	}
}
