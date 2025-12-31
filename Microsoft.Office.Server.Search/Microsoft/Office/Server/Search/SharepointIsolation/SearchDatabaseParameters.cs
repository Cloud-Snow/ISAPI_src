using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.SharepointIsolation;

internal sealed class SearchDatabaseParameters : Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters
{
	private readonly SPDatabaseParameters databaseParameters;

	public string Database => databaseParameters.Database;

	public string Server => databaseParameters.Server;

	public string Username => databaseParameters.Username;

	public string Password => databaseParameters.Password;

	public string FailoverPartner => databaseParameters.FailoverPartner;

	public SearchDatabaseParameters(string databaseName, string databaseServer)
	{
		databaseParameters = SPDatabaseParameters.CreateParameters(databaseName, databaseServer, SPDatabaseParameterOptions.None);
	}

	public SearchDatabaseParameters(SPDatabaseParameters databaseParameters)
	{
		this.databaseParameters = databaseParameters;
	}

	public void Validate(SPDatabaseValidation options)
	{
		databaseParameters.Validate(options);
	}

	public SPDatabaseServiceInstance EnsureServiceInstance()
	{
		return databaseParameters.EnsureServiceInstance();
	}

	internal static Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters CreateUniqueNameDatabase(string databaseName)
	{
		SPDatabaseParameters sPDatabaseParameters = SPDatabaseParameters.CreateParameters(databaseName, SPDatabaseParameterOptions.GenerateUniqueName);
		return new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters(sPDatabaseParameters);
	}
}
