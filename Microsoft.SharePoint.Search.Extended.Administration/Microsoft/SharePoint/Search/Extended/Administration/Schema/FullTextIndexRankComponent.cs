using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface FullTextIndexRankComponent
{
	FullTextIndex FullTextIndexReference { get; }

	int ProximityWeight { get; set; }

	int ContextWeight { get; set; }

	void SetImportanceLevelWeight(FullTextIndexImportanceLevel ImportanceLevel, int Weight);

	int GetImportanceLevelWeight(FullTextIndexImportanceLevel ImportanceLevel);

	void Update();

	void Delete();
}
