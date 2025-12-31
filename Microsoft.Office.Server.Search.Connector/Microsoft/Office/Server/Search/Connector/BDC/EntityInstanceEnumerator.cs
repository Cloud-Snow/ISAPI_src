using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.Office.Server.Search.Connector.BDC;

internal abstract class EntityInstanceEnumerator<T> : IEnumerator<T>, IDisposable, IEnumerator where T : class
{
	private IFilterCollection filters;

	private IEntityInstanceEnumerator entityInstanceEnumerator;

	private SynchronizationCookieContainer cookieContainer;

	private bool isDisposed;

	internal SynchronizationCookieContainer Cookies
	{
		set
		{
			cookieContainer = value;
		}
	}

	public T Current
	{
		get
		{
			if (entityInstanceEnumerator == null)
			{
				throw new InvalidOperationException();
			}
			return MorphEntityInstance(entityInstanceEnumerator.Current);
		}
	}

	object IEnumerator.Current => Current;

	private void EnsureFilters()
	{
		if (filters == null)
		{
			filters = GetFilters();
		}
	}

	internal void SetLastModifiedTimestampCriterea(DateTime lastModifiedTimeStamp)
	{
		EnsureFilters();
		foreach (IFilter filter in filters)
		{
			IUserInputFilter userInputFilter = filter as IUserInputFilter;
			INamedPropertyDictionary properties = filter.FilterDescriptor.GetProperties();
			if (userInputFilter != null && properties.ContainsKey("CrawlStartTime"))
			{
				for (int i = 0; i < userInputFilter.ValueCount; i++)
				{
					userInputFilter[i] = lastModifiedTimeStamp;
				}
			}
		}
	}

	internal void SetIdsOnlyCriterea(bool idsOnly)
	{
		EnsureFilters();
		foreach (IFilter filter in filters)
		{
			IUserInputFilter userInputFilter = filter as IUserInputFilter;
			INamedPropertyDictionary properties = filter.FilterDescriptor.GetProperties();
			if (userInputFilter != null && properties.ContainsKey("EnumerateIdsOnly"))
			{
				for (int i = 0; i < userInputFilter.ValueCount; i++)
				{
					userInputFilter[i] = idsOnly;
				}
			}
		}
	}

	public void Dispose()
	{
		Dispose(disposing: true);
	}

	protected void Dispose(bool disposing)
	{
		if (isDisposed)
		{
			return;
		}
		isDisposed = true;
		if (entityInstanceEnumerator != null)
		{
			entityInstanceEnumerator.Close();
			if (cookieContainer != null)
			{
				cookieContainer.SetCookiesFromFilters(filters);
			}
			entityInstanceEnumerator.Dispose();
		}
		if (disposing)
		{
			GC.SuppressFinalize(this);
		}
	}

	public bool MoveNext()
	{
		if (entityInstanceEnumerator == null)
		{
			EnsureFilters();
			if (cookieContainer != null)
			{
				cookieContainer.SetFiltersFromCookie(filters);
			}
			entityInstanceEnumerator = Execute(filters);
			if (entityInstanceEnumerator is IBatchableEntityInstanceEnumerator batchableEntityInstanceEnumerator)
			{
				batchableEntityInstanceEnumerator.IsBatchingEnabled = true;
				batchableEntityInstanceEnumerator.OnBatchCompletion += OnBatchCompletion;
			}
		}
		return entityInstanceEnumerator.MoveNext();
	}

	private void OnBatchCompletion(object sender, BatchCompletionEventArgs args)
	{
		args.AdvanceToNextBatch = true;
	}

	public void Reset()
	{
		throw new NotSupportedException();
	}

	protected abstract IFilterCollection GetFilters();

	protected abstract IEntityInstanceEnumerator Execute(IFilterCollection filters);

	protected abstract T MorphEntityInstance(IEntityInstance iei);
}
