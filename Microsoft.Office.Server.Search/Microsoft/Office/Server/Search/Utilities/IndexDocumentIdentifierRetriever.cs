using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Utilities;

public sealed class IndexDocumentIdentifierRetriever
{
	private readonly SearchServiceApplication searchApp;

	public IndexDocumentIdentifierRetriever(SearchServiceApplication searchApp)
	{
		this.searchApp = searchApp;
	}

	public long[] RetrieveDocumentIdentifiers(long firstIdentifier)
	{
		SystemClient systemClient = searchApp.GetSystemClient();
		try
		{
			IIndexDiagnostics managementAgentClient = systemClient.GetManagementAgentClient<IIndexDiagnostics>(systemClient.NodeName, "IndexController");
			return managementAgentClient.GetDocumentIdentifiers(firstIdentifier);
		}
		finally
		{
			systemClient.Disconnect();
		}
	}
}
