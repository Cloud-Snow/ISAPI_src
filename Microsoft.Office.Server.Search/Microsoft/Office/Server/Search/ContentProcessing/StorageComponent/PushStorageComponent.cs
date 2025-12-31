using System;
using System.Threading;
using Microsoft.Ceres.ContentEngine.ContentPush.AzureBroker;
using Microsoft.Ceres.ContentEngine.Services.ContentPush;
using Microsoft.Ceres.ContentEngine.Services.ContentPush.Manager;
using Microsoft.Ceres.ContentEngine.Services.ContentPush.Storage.IdMapping;
using Microsoft.Ceres.ContentEngine.Services.ContentPush.Storage.Queue;
using Microsoft.Ceres.ContentEngine.Services.ContentPush.Storage.Status;
using Microsoft.Ceres.CoreServices.Services.Container;
using Microsoft.Ceres.CoreServices.Services.DependencyInjection;
using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Office.Server.Search.ContentProcessing.AzureBroker;
using Microsoft.Office.Server.Search.ContentProcessing.StorageComponent.Storage;
using Microsoft.Office.Server.Search.ContentProcessing.Util;

namespace Microsoft.Office.Server.Search.ContentProcessing.StorageComponent;

public class PushStorageComponent : AbstractContainerConfigurable
{
	private const int MaxTryCount = 3;

	private const int MinMinutesInactive = 2;

	private INodeLocal nodeLocal;

	private readonly Microsoft.Office.Server.Search.ContentProcessing.StorageComponent.Storage.FacetedDbStorageService storageService;

	private Microsoft.Office.Server.Search.ContentProcessing.StorageComponent.StorageWatchDog watchDog;

	private Timer watchDogTimer;

	private readonly object timerLock = new object();

	private bool isShuttingDown;

	private readonly Microsoft.Office.Server.Search.ContentProcessing.StorageComponent.AzureCredentialsService credentialsService;

	private IPushTenantMapper pushTenantMapper;

	public override Type ConfigurationType => null;

	[Exposed]
	public IMappingStorage IdMappingStorage => storageService;

	[Exposed]
	public IQueueStorage<ProcessingDocument> QueueStorage => storageService;

	[Exposed]
	public IStatusStorage<Status> StatusStorage => storageService;

	[Exposed]
	public IAzureCredentialsService AzureCredentialsService => credentialsService;

	[Exposed]
	public IPushTenantMapper PushTenantMapper => pushTenantMapper;

	public PushStorageComponent()
	{
		storageService = new Microsoft.Office.Server.Search.ContentProcessing.StorageComponent.Storage.FacetedDbStorageService(TimeSpan.FromMilliseconds(200.0));
		credentialsService = new Microsoft.Office.Server.Search.ContentProcessing.StorageComponent.AzureCredentialsService();
	}

	[Injected]
	public void SetNode(INodeLocal node)
	{
		nodeLocal = node;
		storageService.LocalNode = nodeLocal;
	}

	public override void Readying()
	{
		if (watchDog == null)
		{
			watchDog = new Microsoft.Office.Server.Search.ContentProcessing.StorageComponent.StorageWatchDog(nodeLocal, storageService, 2, 3);
			watchDogTimer = new Timer(RunWatchDog, null, 60000, -1);
		}
		pushTenantMapper = new Microsoft.Office.Server.Search.ContentProcessing.AzureBroker.PushTenantMapper(Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetSearchServiceApplication(nodeLocal));
	}

	public override void ShuttingDown()
	{
		lock (timerLock)
		{
			isShuttingDown = true;
			if (watchDogTimer != null)
			{
				watchDogTimer.Change(-1, -1);
				WaitHandle waitHandle = new AutoResetEvent(initialState: false);
				watchDogTimer.Dispose(waitHandle);
				waitHandle.WaitOne();
			}
		}
		base.ShuttingDown();
	}

	internal void RunWatchDog(object args)
	{
		lock (timerLock)
		{
			if (isShuttingDown)
			{
				return;
			}
		}
		watchDog.Run();
		lock (timerLock)
		{
			if (!isShuttingDown)
			{
				watchDogTimer.Change(60000, -1);
			}
		}
	}
}
