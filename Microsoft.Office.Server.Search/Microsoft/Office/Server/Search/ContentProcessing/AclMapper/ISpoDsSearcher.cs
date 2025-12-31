using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.ContentProcessing.AclMapper;

public interface ISpoDsSearcher
{
	int SetOnPremiseSecurityIdentifierPropertyName(string property);

	string GetOnPremiseSecurityIdentifierPropertyName();

	int SetWindowsLiveNetIdPropertyName(string property);

	int SetObjectSidPropertyName(string property);

	void SetQuery(string query);

	void SetFilter(string filter);

	IEnumerable<ISpoDsSearchResult> Execute();
}
