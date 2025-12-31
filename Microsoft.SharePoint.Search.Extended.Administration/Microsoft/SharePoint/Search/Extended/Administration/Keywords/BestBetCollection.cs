using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface BestBetCollection : ICollection<BestBet>, IEnumerable<BestBet>, IEnumerable
{
	BestBet this[string name] { get; }

	BestBet GetBestBet(string name);

	BestBet AddBestBet(string name);

	BestBet AddBestBet(string name, Context cx);

	BestBet AddBestBet(string name, Uri uri);

	BestBet AddBestBet(string name, Uri uri, Context cx);

	BestBet AddBestBet(string name, string teaser, string teaserContentType, Uri uri);

	BestBet AddBestBet(string name, string description, string teaser, string teaserContentType, Uri uri, short? position, DateTime? startTime, DateTime? endtime, Context cx);

	bool RemoveBestBet(string name);

	bool ContainsBestBet(string name);

	IEnumerator<BestBet> GetEnumerator(BestBetSortField sortField, SortDirection sortDirection, int offset, int count);

	IEnumerator<BestBet> GetEnumerator(BestBetSortField sortField, SortDirection sortDirection);
}
