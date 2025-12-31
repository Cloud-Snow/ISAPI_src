using System.Collections.ObjectModel;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Taxonomy.Generic;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "FE04AF02-93FA-4fe5-ACEB-844A6B4721D8", CollectionChildItemType = typeof(HashTag))]
public class HashTagCollection : GenericCollection<HashTag>
{
	internal HashTagCollection(Collection<HashTag> collection)
		: base(collection)
	{
	}
}
