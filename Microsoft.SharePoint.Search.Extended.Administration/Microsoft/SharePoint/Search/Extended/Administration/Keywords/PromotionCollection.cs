using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface PromotionCollection : ICollection<Promotion>, IEnumerable<Promotion>, IEnumerable
{
	Promotion this[string identity] { get; }

	int PromotionCount { get; }

	int DemotionCount { get; }

	Promotion GetPromotion(string name);

	Promotion AddPromotion(string name);

	Promotion AddPromotion(string name, Context context);

	Promotion AddPromotion(string name, string description, int boostValue, DateTime? start, DateTime? end, Context context);

	bool RemovePromotion(string name);

	bool ContainsPromotion(string name);

	IEnumerator<Promotion> GetEnumerator(PromotionSortField sortField, SortDirection sortDirection, int offset, int count);

	IEnumerator<Promotion> GetEnumerator(PromotionSortField sortField, SortDirection sortDirection);

	IEnumerator<Promotion> GetPromotionEnumerator(PromotionSortField sortField, SortDirection sortDirection, int offset, int count);

	IEnumerator<Promotion> GetPromotionEnumerator(PromotionSortField sortField, SortDirection sortDirection);

	IEnumerator<Promotion> GetPromotionEnumerator();

	IEnumerator<Promotion> GetDemotionEnumerator(PromotionSortField sortField, SortDirection sortDirection, int offset, int count);

	IEnumerator<Promotion> GetDemotionEnumerator(PromotionSortField sortField, SortDirection sortDirection);

	IEnumerator<Promotion> GetDemotionEnumerator();
}
