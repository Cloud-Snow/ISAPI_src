using System;
using System.Globalization;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.Query;

internal static class QueryPropertiesTemplateBuilderFactory
{
	public static readonly string WebRootPseudoHost = "webroot";

	public static Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder CreateBuilder(Uri queryPropertiesUri)
	{
		if (queryPropertiesUri == null)
		{
			throw new ArgumentNullException("queryPropertiesUri");
		}
		if (string.Compare(queryPropertiesUri.Host, WebRootPseudoHost, StringComparison.Ordinal) != 0)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Query_DisallowedQueryPropertiesTemplateUrlHostFormat), new object[2] { "The specified URL contains a disallowed host. The only allowed value is &quot;{0}&quot;.", WebRootPseudoHost }));
		}
		Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder queryPropertiesTemplateBuilder = null;
		string scheme = queryPropertiesUri.Scheme;
		if (string.Compare(scheme, Microsoft.Office.Server.Search.Query.ResultsWebPartQueryPropertiesTemplateBuilder.UriScheme, StringComparison.Ordinal) == 0)
		{
			return new Microsoft.Office.Server.Search.Query.ResultsWebPartQueryPropertiesTemplateBuilder(queryPropertiesUri);
		}
		if (string.Compare(scheme, Microsoft.Office.Server.Search.Query.SiteSearchQueryPropertiesTemplateBuilder.UriScheme, StringComparison.Ordinal) == 0)
		{
			return new Microsoft.Office.Server.Search.Query.SiteSearchQueryPropertiesTemplateBuilder();
		}
		if (string.Compare(scheme, Microsoft.Office.Server.Search.Query.FileQueryPropertiesTemplateBuilder.UriScheme, StringComparison.Ordinal) == 0)
		{
			return new Microsoft.Office.Server.Search.Query.FileQueryPropertiesTemplateBuilder(queryPropertiesUri);
		}
		string text = string.Join(",", Microsoft.Office.Server.Search.Query.ResultsWebPartQueryPropertiesTemplateBuilder.UriScheme, Microsoft.Office.Server.Search.Query.SiteSearchQueryPropertiesTemplateBuilder.UriScheme, Microsoft.Office.Server.Search.Query.FileQueryPropertiesTemplateBuilder.UriScheme);
		throw new SPException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Query_InvalidQueryPropertiesTemplateUriSchemaFormat), new object[2] { queryPropertiesUri, text }));
	}
}
