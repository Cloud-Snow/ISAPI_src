using System;
using System.Threading;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query;

internal static class ImportPeopleNamesFactory
{
	private static Microsoft.Office.Server.Search.Query.PeopleNamesImportManager _singletonPeopleNamesImportManager;

	private static object lockObject;

	private static object LockObject
	{
		get
		{
			if (lockObject == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref lockObject, value, null);
			}
			return lockObject;
		}
	}

	public static void EnsurePeopleNamesImportJob(SearchServiceApplication searchApp, Guid dummyTenantId)
	{
		if (_singletonPeopleNamesImportManager != null || !(searchApp != null))
		{
			return;
		}
		lock (LockObject)
		{
			if (_singletonPeopleNamesImportManager == null)
			{
				_singletonPeopleNamesImportManager = Microsoft.Office.Server.Search.Query.PeopleNamesImportManager.ProvisionPeopleNamesImportManager(searchApp, dummyTenantId);
			}
		}
	}
}
