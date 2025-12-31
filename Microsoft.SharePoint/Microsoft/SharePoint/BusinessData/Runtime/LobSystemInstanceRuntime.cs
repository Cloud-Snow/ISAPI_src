using System;
using System.Collections.Generic;
using System.Security.Authentication;
using System.Threading;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class LobSystemInstanceRuntime
{
	private static LobSystemInstanceRuntime instance;

	private static object sync = new object();

	public static LobSystemInstanceRuntime Instance
	{
		get
		{
			if (instance == null)
			{
				lock (sync)
				{
					if (instance == null)
					{
						instance = new LobSystemInstanceRuntime();
					}
				}
			}
			return instance;
		}
	}

	protected LobSystemInstanceRuntime()
	{
	}

	public void OpenConnection(ILobSystemInstance thisLobSystemInstance, IDictionary<Thread, object> threadConnectionDictionary)
	{
		EnsureSystemTypeIsEnabled(thisLobSystemInstance);
		try
		{
			OpenConnectionInternal(thisLobSystemInstance, threadConnectionDictionary);
		}
		catch (SsoAuthenticationException ex)
		{
			bool flag = false;
			INamedPropertyDictionary properties = thisLobSystemInstance.GetProperties();
			if (properties.ContainsKey("SsoProviderImplementation"))
			{
				ULS.SendTraceTag(1714971749u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Handling SSO AuthenticationException since SSO Provider is available for LobSystemInstance '" + thisLobSystemInstance.Name + "'");
				ISecureStoreProvider ssoProvider = LobSystemInstancePropertyParser.GetSsoProvider(properties, "SsoProviderImplementation");
				try
				{
					ssoProvider.DeleteCredentials(ex.TargetApplication);
					ULS.SendTraceTag(1714971750u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Deleted SSO credentials");
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1714971751u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Delete credentials failed: " + ex2.ToString());
					flag = true;
				}
				if (flag)
				{
					throw;
				}
				ULS.SendTraceTag(1714971752u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Retrying OpenConnection on LobSystemInstance '" + thisLobSystemInstance.Name + "' after deleting credentials.");
				OpenConnectionInternal(thisLobSystemInstance, threadConnectionDictionary);
				return;
			}
			throw;
		}
	}

	private void OpenConnectionInternal(ILobSystemInstance thisLobSystemInstance, IDictionary<Thread, object> threadConnectionDictionary)
	{
		lock (threadConnectionDictionary)
		{
			if (threadConnectionDictionary.ContainsKey(Thread.CurrentThread))
			{
				throw new CannotConnectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_LobSystemInstance_cs0"));
			}
			ULS.SendTraceTag(1714971753u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Opening connection to SystemInstance: " + thisLobSystemInstance.Name);
			try
			{
				object connection = ConnectionManagerFactory.Value.GetConnectionManager(thisLobSystemInstance).GetConnection();
				threadConnectionDictionary[Thread.CurrentThread] = connection;
			}
			catch (InvalidCredentialException inner)
			{
				throw new Microsoft.BusinessData.Runtime.AuthenticationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_LobSystemInstance_LobAccessDenied"), inner);
			}
			catch (System.Security.Authentication.AuthenticationException inner2)
			{
				throw new Microsoft.BusinessData.Runtime.AuthenticationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_LobSystemInstance_LobAccessDenied"), inner2);
			}
		}
	}

	public void AssociateConnection(ILobSystemInstance thisLobSystemInstance, IDictionary<Thread, object> threadConnectionDictionary, object connection)
	{
		lock (threadConnectionDictionary)
		{
			if (threadConnectionDictionary.ContainsKey(Thread.CurrentThread))
			{
				throw new CannotConnectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_LobSystemInstance_cs0"));
			}
			ULS.SendTraceTag(1714971754u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Opening connection to SystemInstance: " + thisLobSystemInstance.Name);
			threadConnectionDictionary[Thread.CurrentThread] = connection;
		}
	}

	public object GetCurrentConnection(ILobSystemInstance thisLobSystemInstance, IDictionary<Thread, object> threadConnectionDictionary)
	{
		lock (threadConnectionDictionary)
		{
			ULS.SendTraceTag(1714971755u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Checking for current connection to SystemInstance: " + thisLobSystemInstance.Name);
			if (threadConnectionDictionary.ContainsKey(Thread.CurrentThread))
			{
				return threadConnectionDictionary[Thread.CurrentThread];
			}
			return null;
		}
	}

	public void CloseConnection(ILobSystemInstance thisLobSystemInstance, IDictionary<Thread, object> threadConnectionDictionary)
	{
		lock (threadConnectionDictionary)
		{
			if (!threadConnectionDictionary.ContainsKey(Thread.CurrentThread))
			{
				throw new CannotConnectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_LobSystemInstance_cs1"));
			}
			ULS.SendTraceTag(1714971756u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Closing connection to SystemInstance: " + thisLobSystemInstance.Name);
			object connection = threadConnectionDictionary[Thread.CurrentThread];
			ConnectionManagerFactory.Value.GetConnectionManager(thisLobSystemInstance).CloseConnection(connection);
			threadConnectionDictionary.Remove(Thread.CurrentThread);
		}
	}

	public void DisassociateConnection(ILobSystemInstance thisLobSystemInstance, IDictionary<Thread, object> threadConnectionDictionary)
	{
		lock (threadConnectionDictionary)
		{
			if (!threadConnectionDictionary.ContainsKey(Thread.CurrentThread))
			{
				throw new CannotConnectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_LobSystemInstance_cs1"));
			}
			ULS.SendTraceTag(1714971757u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Closing connection to SystemInstance: " + thisLobSystemInstance.Name);
			_ = threadConnectionDictionary[Thread.CurrentThread];
			threadConnectionDictionary.Remove(Thread.CurrentThread);
		}
	}

	public void FlushConnections(ILobSystemInstance thisLobSystemInstance, IDictionary<Thread, object> threadConnectionDictionary)
	{
		ConnectionManagerFactory.Value.GetConnectionManager(thisLobSystemInstance).FlushConnections();
	}

	internal static void EnsureSystemTypeIsEnabled(ILobSystemInstance lobSystemInstance)
	{
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (lobSystemInstance.GetLobSystem().Catalog is DatabaseBackedMetadataCatalog { ServiceApplicationProxy: var serviceApplicationProxy })
		{
			SystemType systemType = lobSystemInstance.GetLobSystem().SystemType;
			if (!serviceApplicationProxy.IsSystemTypeEnabled(systemType))
			{
				ULS.SendTraceTag(402002u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Execution of SystemType '{0}' is disabled. SystemType '{0}' can be enabled by executing the method 'EnableSystemType' on BdcServiceApplicationProxy in SharePoint Management Shell. Sample script to enable SystemType '{0}': $proxy=Get-SPServiceApplicationProxy | where {2}$_ -match \"{1}\"{3}; $proxy.EnableSystemType(\"{0}\", $true) Recycling of IIS (on all SharePoint machines within the farm) is required for this command to take effect.", systemType, serviceApplicationProxy.Name, "{", "}");
				throw new InvalidOperationException();
			}
		}
	}

	internal static void EnsureBdcIsUnPartitioned(ILobSystemInstance lobSystemInstance)
	{
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (lobSystemInstance.GetLobSystem().Catalog is DatabaseBackedMetadataCatalog databaseBackedMetadataCatalog)
		{
			SPPartitionOptions partitionOptions = SPServiceApplicationProxyUtilities.GetPartitionOptions(databaseBackedMetadataCatalog.ServiceApplicationProxy);
			if (partitionOptions == SPPartitionOptions.UniquePartitionPerSubscription || databaseBackedMetadataCatalog.PartitionId != SPServiceApplicationUtilities.DefaultPartitionId)
			{
				ULS.SendTraceTag(402003u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "BDC is in partitioned mode. Execution of SystemType '{0}' is not allowed in partitioned mode.", lobSystemInstance.GetLobSystem().SystemType);
				throw new InvalidOperationException();
			}
		}
	}
}
