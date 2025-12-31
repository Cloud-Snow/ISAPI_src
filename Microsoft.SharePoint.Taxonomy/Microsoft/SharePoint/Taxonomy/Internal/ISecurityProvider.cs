using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Taxonomy.Internal;

internal interface ISecurityProvider
{
	TaxonomyRights GetTaxonomyRights(SPAcl<TaxonomyRights> acl);
}
