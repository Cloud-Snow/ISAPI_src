using System;
using System.Threading;
using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Office.Server.Search.ContentProcessing.StorageComponent.Storage;

namespace Microsoft.Office.Server.Search.ContentProcessing.StorageComponent;

internal class StorageWatchDog
{
	private static readonly string componentName = typeof(Microsoft.Office.Server.Search.ContentProcessing.StorageComponent.StorageWatchDog).FullName;

	private INodeLocal localNode;

	private readonly Microsoft.Office.Server.Search.ContentProcessing.StorageComponent.Storage.FacetedDbStorageService storage;

	private readonly int minMinutesInactive;

	private readonly int maxTryCount;

	internal StorageWatchDog(INodeLocal nodeLocal, Microsoft.Office.Server.Search.ContentProcessing.StorageComponent.Storage.FacetedDbStorageService storageService, int minMinutesInactive, int maxTryCount)
	{
		this.minMinutesInactive = minMinutesInactive;
		this.maxTryCount = maxTryCount;
		localNode = nodeLocal;
		storage = storageService;
	}

	internal void Run()
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(4745158u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Verbose, componentName + " : StorageWatchDog running clean up iteration.");
		}
		try
		{
			long[] array = storage.Ressurrect(minMinutesInactive, maxTryCount);
			if (array != null && array.Length > 0)
			{
				ULS.SendTraceTag(4825876u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Monitorable, componentName + " : StorageWatchDog removed {0} items from the processing queue. The internal ids are [{1}]", array.Length, string.Join(",", array));
			}
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception)
		{
			ULS.SendTraceTag(4825877u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.High, componentName + " : StorageWatchDog encountered an unexpected failure while talking to the storage layer.");
		}
	}
}
