using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface RankProfile
{
	string Name { get; }

	bool isDefault { get; }

	string RankModelName { get; set; }

	long StopWordThreshold { get; set; }

	long PositionStopWordThreshold { get; set; }

	int QualityWeight { get; set; }

	int AuthorityWeight { get; set; }

	int QueryAuthorityWeight { get; set; }

	int FreshnessWeight { get; set; }

	ManagedProperty FreshnessManagedPropertyReference { get; set; }

	DateTimeResolutionType FreshnessResolution { get; set; }

	void makeDefault();

	QualityComponentCollection GetQualityComponents();

	FullTextIndexRankCollection GetFullTextIndexRanks();

	ManagedPropertyBoostCollection GetManagedPropertyBoosts();

	void Delete();

	void Update();
}
