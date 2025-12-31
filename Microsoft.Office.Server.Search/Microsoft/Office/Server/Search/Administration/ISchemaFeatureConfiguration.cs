namespace Microsoft.Office.Server.Search.Administration;

internal interface ISchemaFeatureConfiguration
{
	bool QueryIndexForImplicitProperties(SearchObjectOwner tenant);

	bool IsSPO();
}
