using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient.Linguistics;

internal class TermEntityExtractorCollectionImpl : ServiceClient<ServiceLocator<TermEntityExtractorService>, TermEntityExtractorService>, TermEntityExtractorCollection, LinguisticsCollection<TermEntityExtractor>, ICollection<TermEntityExtractor>, IEnumerable<TermEntityExtractor>, IEnumerable
{
	public int Count => interceptor.Execute(() => base.Service.GetAll().Count);

	public bool IsReadOnly => true;

	public TermEntityExtractorCollectionImpl(ServiceLocator<TermEntityExtractorService> serviceLocator)
		: base(serviceLocator)
	{
	}

	public IEnumerator<TermEntityExtractor> GetEnumerator()
	{
		List<TermEntityExtractor> list = new List<TermEntityExtractor>();
		ICollection<LinguisticsIdentifierDTO> collection = interceptor.Execute(() => base.Service.GetAll());
		foreach (LinguisticsIdentifierDTO item in collection)
		{
			list.Add(new TermEntityExtractorImpl(item, serviceLocator));
		}
		return list.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public void Add(TermEntityExtractor item)
	{
		throw new NotSupportedException("Collection is readonly");
	}

	public void Clear()
	{
		throw new NotSupportedException("Collection is readonly");
	}

	public bool Contains(TermEntityExtractor item)
	{
		return interceptor.Execute(() => base.Service.Contains(new LinguisticsIdentifierDTO(item.Name, item.Language)));
	}

	public void CopyTo(TermEntityExtractor[] array, int arrayIndex)
	{
		if (array == null)
		{
			throw new ArgumentNullException();
		}
		if (arrayIndex < 0)
		{
			throw new ArgumentOutOfRangeException();
		}
		ICollection<LinguisticsIdentifierDTO> collection = interceptor.Execute(() => base.Service.Get(SortField.Name, SortDirection.Ascending, arrayIndex, int.MaxValue));
		if (collection.Count + arrayIndex > array.Length)
		{
			throw new ArgumentException("The number of elements in the source ICollection is greater\n                                                        than the available space from index to the end of the destination array.");
		}
		int num = 0;
		foreach (LinguisticsIdentifierDTO item in collection)
		{
			array[arrayIndex + num] = new TermEntityExtractorImpl(item, serviceLocator);
			num++;
		}
	}

	public bool Remove(TermEntityExtractor item)
	{
		throw new NotSupportedException("Collection is readonly");
	}

	public IEnumerator<TermEntityExtractor> GetEnumerator(SortField sortField, SortDirection sortDirection, int offset, int count)
	{
		if (offset < 0)
		{
			throw new ArgumentOutOfRangeException("The requested offset is " + offset + ", but cannot be negative");
		}
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("The requested count is " + count + ", but cannot be negative");
		}
		List<TermEntityExtractor> list = new List<TermEntityExtractor>();
		ICollection<LinguisticsIdentifierDTO> collection = interceptor.Execute(() => base.Service.Get(sortField, sortDirection, offset, count));
		foreach (LinguisticsIdentifierDTO item in collection)
		{
			list.Add(new TermEntityExtractorImpl(item, serviceLocator));
		}
		return list.GetEnumerator();
	}

	public IEnumerator<TermEntityExtractor> GetEnumerator(SortField sortField, SortDirection sortDirection)
	{
		return GetEnumerator(sortField, sortDirection, 0, int.MaxValue);
	}

	public IEnumerator<TermEntityExtractor> GetEnumerator(SortField sortField)
	{
		return GetEnumerator(sortField, SortDirection.Ascending);
	}

	public IEnumerator<TermEntityExtractor> GetEnumerator(int offset, int count)
	{
		return GetEnumerator(SortField.Name, SortDirection.Ascending, offset, count);
	}
}
