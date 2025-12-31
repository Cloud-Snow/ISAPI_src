using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class PropsetCategoryMappingCollectionImpl : List<Guid>, PropsetMappingCollection, IList<Guid>, ICollection<Guid>, IEnumerable<Guid>, IEnumerable
{
}
