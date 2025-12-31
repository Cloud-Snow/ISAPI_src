using System.Collections.Generic;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.Query.Gateway;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.RefinementUtilities;

internal interface IManagedPropertyInfoProvider
{
	IEnumerable<ManagedPropertyInfo> GetAllRefinableProperties(Microsoft.Office.Server.Search.RefinementUtilities.SiteCollectionReference siteCollectionReference);

	IEnumerable<Microsoft.Office.Server.Search.RefinementUtilities.RefinableManagedPropertyInfo> GetRefinableManagedPropertyInfos(Microsoft.Office.Server.Search.RefinementUtilities.SiteCollectionReference siteCollectionReference, double percentageThreshold = 0.8, Microsoft.Office.Server.Search.RefinementUtilities.TermReference? termReference = null);

	IEnumerable<Microsoft.Office.Server.Search.RefinementUtilities.RefinerData> GetValuesForRefinableProperties(Microsoft.Office.Server.Search.RefinementUtilities.SiteCollectionReference siteCollectionReference, IEnumerable<string> refiners, Microsoft.Office.Server.Search.RefinementUtilities.TermReference term, int maxItems, out long hitCount);

	IEnumerable<Refinement> GetValuesForRefinableProperty(SPSite siteCollection, string managedPropertyName, KeywordQuery query, int maxItems, out long hitCount);

	IEnumerable<Refinement> GetValuesForRefinableProperty(Microsoft.Office.Server.Search.RefinementUtilities.SiteCollectionReference siteCollectionReference, string managedPropertyName, Microsoft.Office.Server.Search.RefinementUtilities.TermReference term, int maxItems, out long hitCount);

	IEnumerable<object> GetSampleValuesForManagedProperty(string managedPropertyName, Microsoft.Office.Server.Search.RefinementUtilities.TermReference termReference, int numRowsToSampleFrom);

	AliasInfoCollection GetAllAliases(Microsoft.Office.Server.Search.RefinementUtilities.SiteCollectionReference siteCollectionReference);
}
