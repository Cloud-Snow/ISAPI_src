using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.SharepointIsolation;

namespace Microsoft.Office.Server.Search.Utilities;

internal static class DatabaseParameterExtractor
{
	internal static Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters GetSingleDatabaseParameters(string databaseRole, Dictionary<string, Dictionary<string, string>> databaseRoleMap)
	{
		IEnumerable<Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters> databasesParameters = GetDatabasesParameters(databaseRole, databaseRoleMap);
		try
		{
			return databasesParameters.Single();
		}
		catch (InvalidOperationException)
		{
			string text = $"Expected only one DB with role {databaseRole}";
			ULS.SendTraceTag(6616087u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, text);
			throw new InvalidOperationException(text);
		}
	}

	internal static IEnumerable<Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters> GetDatabasesParameters(string databaseRole, Dictionary<string, Dictionary<string, string>> databaseRoleMap)
	{
		Dictionary<string, string> dictionary = databaseRoleMap[databaseRole];
		VerifyAtLeastOneDatabase(dictionary, databaseRole);
		return dictionary.Select((KeyValuePair<string, string> database) => new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters(database.Key, database.Value)).ToList();
	}

	private static void VerifyAtLeastOneDatabase(Dictionary<string, string> databaseMap, string databaseRole)
	{
		if (databaseMap == null || databaseMap.Count == 0)
		{
			string text = $"No preconfigured DB with role {databaseRole} found during static search service application deployment.";
			ULS.SendTraceTag(6616088u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, text);
			throw new InvalidOperationException(text);
		}
	}
}
