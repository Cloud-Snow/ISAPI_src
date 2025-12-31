using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.RefinementUtilities;

internal class RefinerConfigurationEqualityComparer : IEqualityComparer<Microsoft.Office.Server.Search.RefinementUtilities.RefinerConfiguration>
{
	public bool Equals(Microsoft.Office.Server.Search.RefinementUtilities.RefinerConfiguration refinerConfiguration, Microsoft.Office.Server.Search.RefinementUtilities.RefinerConfiguration other)
	{
		if (object.ReferenceEquals(null, other))
		{
			return false;
		}
		if (object.ReferenceEquals(refinerConfiguration, other))
		{
			return true;
		}
		if (object.Equals(other.propertyName, refinerConfiguration.propertyName) && object.Equals(other.displayName, refinerConfiguration.displayName) && object.Equals(other.displayTemplate, refinerConfiguration.displayTemplate) && other.deepHits == refinerConfiguration.deepHits && other.SortBy == refinerConfiguration.SortBy && other.SortOrder == refinerConfiguration.SortOrder && other.maxNumberRefinementOptions == refinerConfiguration.maxNumberRefinementOptions)
		{
			return object.Equals(other.type, refinerConfiguration.type);
		}
		return false;
	}

	public int GetHashCode(Microsoft.Office.Server.Search.RefinementUtilities.RefinerConfiguration refinerConfiguration)
	{
		int num = ((refinerConfiguration.propertyName != null) ? refinerConfiguration.propertyName.GetHashCode() : 0);
		num = (num * 397) ^ ((refinerConfiguration.displayName != null) ? refinerConfiguration.displayName.GetHashCode() : 0);
		num = (num * 397) ^ ((refinerConfiguration.displayTemplate != null) ? refinerConfiguration.displayTemplate.GetHashCode() : 0);
		num = (num * 397) ^ (int)refinerConfiguration.SortBy;
		num = (num * 397) ^ (int)refinerConfiguration.SortOrder;
		num = (num * 397) ^ refinerConfiguration.maxNumberRefinementOptions;
		num = (num * 397) ^ refinerConfiguration.deepHits;
		return (num * 397) ^ ((refinerConfiguration.type != null) ? refinerConfiguration.type.GetHashCode() : 0);
	}
}
