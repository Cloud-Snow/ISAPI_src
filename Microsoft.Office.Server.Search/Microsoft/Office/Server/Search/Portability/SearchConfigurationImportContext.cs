namespace Microsoft.Office.Server.Search.Portability;

internal class SearchConfigurationImportContext
{
	private Microsoft.Office.Server.Search.Portability.SearchConfigurationWarnings warnings;

	public Microsoft.Office.Server.Search.Portability.SearchConfigurationWarnings Warnings => warnings;

	internal SearchConfigurationImportContext()
	{
		warnings = new Microsoft.Office.Server.Search.Portability.SearchConfigurationWarnings();
	}
}
