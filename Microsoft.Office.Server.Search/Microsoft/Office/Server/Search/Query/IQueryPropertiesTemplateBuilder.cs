namespace Microsoft.Office.Server.Search.Query;

internal interface IQueryPropertiesTemplateBuilder
{
	void CheckPermissions();

	Microsoft.Office.Server.Search.Query.QueryPropertiesTemplate BuildTemplate();
}
