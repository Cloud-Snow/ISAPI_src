using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.SharePoint.Publishing;

internal static class TopicPageUtilities
{
	internal static bool IsFeatureActive(SPWeb web)
	{
		CommonUtilities.ConfirmNotNull(web, "web");
		return web.Features[FeatureIds.RollupPages] != null;
	}

	internal static bool DoesListContainTaxonomyFields(SPList list)
	{
		bool result = false;
		if (list != null)
		{
			foreach (SPField field in list.Fields)
			{
				if (field is TaxonomyField)
				{
					result = true;
					break;
				}
			}
		}
		return result;
	}
}
