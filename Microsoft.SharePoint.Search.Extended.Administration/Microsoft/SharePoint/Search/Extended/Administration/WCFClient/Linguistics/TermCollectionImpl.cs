using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient.Linguistics;

internal class TermCollectionImpl<T, U> : ServiceClient<T, U>, TermCollection, ICollection<string>, IEnumerable<string>, IEnumerable where T : ServiceLocator<U> where U : LinguisticService
{
	private readonly LinguisticsIdentifierDTO linguisticsID;

	private readonly LinguisticTermType type;

	public int Count => interceptor.Execute(() => base.Service.GetAllTerms(linguisticsID, type).Count);

	public bool IsReadOnly => false;

	public TermCollectionImpl(LinguisticsIdentifierDTO id, LinguisticTermType type, T serviceLocator)
		: base(serviceLocator)
	{
		linguisticsID = id;
		this.type = type;
	}

	public IEnumerator<string> GetEnumerator()
	{
		return interceptor.Execute(() => base.Service.GetAllTerms(linguisticsID, type).GetEnumerator());
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public void Add(string item)
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.AddTerm(linguisticsID, type, item);
		});
	}

	public void Clear()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.CleanTerms(linguisticsID, type);
		});
	}

	public bool Contains(string item)
	{
		return interceptor.Execute(() => base.Service.ContainsTerm(linguisticsID, type, item));
	}

	public void CopyTo(string[] array, int arrayIndex)
	{
		throw new NotImplementedException();
	}

	public bool Remove(string item)
	{
		return interceptor.Execute(() => base.Service.RemoveTerm(linguisticsID, type, item));
	}

	public IEnumerator<string> GetEnumerator(SortDirection sortDirection, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		return interceptor.Execute(() => base.Service.GetTerms(linguisticsID, type, sortDirection, offset, count).GetEnumerator());
	}

	public IEnumerator<string> GetEnumerator(SortDirection sortDirection)
	{
		return GetEnumerator(sortDirection, 0, int.MaxValue);
	}

	public IEnumerator<string> GetEnumerator(int offset, int count)
	{
		return GetEnumerator(SortDirection.Ascending, offset, count);
	}
}
