using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Taxonomy.Internal;

internal class SecurityProvider : ISecurityProvider
{
	public static ISecurityProvider Default => new SecurityProvider();

	internal SecurityProvider()
	{
	}

	public TaxonomyRights GetTaxonomyRights(SPAcl<TaxonomyRights> acl)
	{
		return Security.GetTaxonomyRights(acl);
	}
}
