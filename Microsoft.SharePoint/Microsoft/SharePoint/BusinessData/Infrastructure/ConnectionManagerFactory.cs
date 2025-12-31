using System;
using System.Collections.Generic;
using System.Reflection;
using System.Security;
using System.Security.Permissions;
using System.Threading;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.Infrastructure;

internal class ConnectionManagerFactory
{
	private const int LockTimeout = 100000;

	private static volatile ConnectionManagerFactory value;

	private Dictionary<uint, IConnectionManager> connectionManagers = new Dictionary<uint, IConnectionManager>();

	private ReaderWriterLock rwlock = new ReaderWriterLock();

	private static object syncroot = new object();

	public static ConnectionManagerFactory Value
	{
		get
		{
			if (value == null)
			{
				lock (syncroot)
				{
					if (value == null)
					{
						value = new ConnectionManagerFactory();
					}
				}
			}
			return value;
		}
	}

	protected ConnectionManagerFactory()
	{
		BdcEventBroker.Instance.SubscribeRelationshipCacheInvalidation(OnRelationshipCacheInvalidation);
	}

	public IConnectionManager GetConnectionManager(ILobSystemInstance systeminstance)
	{
		PortalLog.EnterFunctionTag(0, ULSCat.msoulscat_SPS_BusinessData, "ConnectionManagerFactory:GetConnectionManager");
		if (systeminstance == null)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ConnectionManagerFactory_cs0"));
		}
		uint key = (uint)systeminstance.Id;
		IConnectionManager connectionManager = null;
		rwlock.AcquireReaderLock(100000);
		try
		{
			if (!connectionManagers.ContainsKey(key))
			{
				LockCookie lockCookie = rwlock.UpgradeToWriterLock(100000);
				try
				{
					if (!connectionManagers.ContainsKey(key))
					{
						Type connectionManagerType = systeminstance.GetLobSystem().ConnectionManagerType;
						if (PortalLog.ShouldLog(PortalLogLevel.Information, ULSCat.msoulscat_SPS_BusinessData))
						{
							PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Creating new ConnectionManager of type " + connectionManagerType.ToString());
						}
						using (new SPMonitoredScope("Microsoft.SharePoint.BusinessData.Infrastructure.ConnectionManagerFactory.GetConnectionManager:  ConnectionManagerType : " + connectionManagerType))
						{
							PermissionSet permissionSet = new PermissionSet(PermissionState.Unrestricted);
							permissionSet.Assert();
							try
							{
								try
								{
									connectionManager = (IConnectionManager)Activator.CreateInstance(connectionManagerType);
								}
								catch (TargetInvocationException ex)
								{
									if (PortalLog.ShouldLog(PortalLogLevel.Critical, ULSCat.msoulscat_SPS_BusinessData))
									{
										PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Error while instantiating connection manager: " + connectionManagerType.AssemblyQualifiedName);
										Exception ex2 = ex;
										int num = 1;
										while (ex2 != null)
										{
											PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Inner exception " + num + ": ");
											PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, ex2.ToString());
											ex2 = ex2.InnerException;
											num++;
										}
									}
									throw ex.InnerException;
								}
								finally
								{
									PermissionSet.RevertAssert();
								}
							}
							catch
							{
								throw;
							}
						}
						connectionManager.Initialize(systeminstance);
						connectionManagers[key] = connectionManager;
					}
				}
				finally
				{
					rwlock.DowngradeFromWriterLock(ref lockCookie);
				}
			}
			connectionManager = connectionManagers[key];
		}
		finally
		{
			rwlock.ReleaseReaderLock();
		}
		PortalLog.LeaveFunctionTag(0, ULSCat.msoulscat_SPS_BusinessData, "ConnectionManagerFactory:GetConnectionManager");
		return connectionManager;
	}

	internal void FlushConnectionManagerFactoryCache()
	{
		rwlock.AcquireWriterLock(100000);
		connectionManagers.Clear();
		rwlock.ReleaseWriterLock();
	}

	internal void OnRelationshipCacheInvalidation(Type metadataObjectType, EventArgs e)
	{
		if (metadataObjectType.Equals(typeof(IMetadataObject)))
		{
			FlushConnectionManagerFactoryCache();
		}
	}
}
