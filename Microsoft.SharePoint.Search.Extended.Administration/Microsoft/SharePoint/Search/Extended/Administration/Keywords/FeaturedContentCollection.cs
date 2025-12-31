using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface FeaturedContentCollection : ICollection<FeaturedContent>, IEnumerable<FeaturedContent>, IEnumerable
{
	FeaturedContent this[string name] { get; }

	FeaturedContent GetFeaturedContent(string name);

	FeaturedContent AddFeaturedContent(string name);

	FeaturedContent AddFeaturedContent(string name, Context cx);

	FeaturedContent AddFeaturedContent(string name, Uri uri);

	FeaturedContent AddFeaturedContent(string name, Uri uri, Context context);

	FeaturedContent AddFeaturedContent(string name, string teaser, string teaserContentType, Uri uri);

	FeaturedContent AddFeaturedContent(string name, string description, string teaser, string teaserContentType, Uri uri, short? position, DateTime? startTime, DateTime? endtime, Context context);

	bool RemoveFeaturedContent(string name);

	bool ContainsFeaturedContent(string name);

	IEnumerator<FeaturedContent> GetEnumerator(FeaturedContentSortField sortField, SortDirection sortDirection, int offset, int count);

	IEnumerator<FeaturedContent> GetEnumerator(FeaturedContentSortField sortField, SortDirection sortDirection);
}
