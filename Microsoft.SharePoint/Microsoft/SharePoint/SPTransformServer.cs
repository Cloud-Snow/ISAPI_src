using System;
using System.Collections;
using System.Net;
using System.Security.Permissions;
using Microsoft.HtmlTrans;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

[Obsolete("This class is obsolete.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPTransformServer
{
	private IHtmlTrLoadBalancer m_LoadBalancer;

	private string m_strLoadBalancerUrl;

	private bool fTriedToGetLoadBalancer;

	private static int maxRetriesForLauncher = 3;

	private string LoadBalancerUrl
	{
		get
		{
			return m_strLoadBalancerUrl;
		}
		set
		{
			m_strLoadBalancerUrl = value;
			if (!m_strLoadBalancerUrl.EndsWith("/HtmlTrLoadBalancer"))
			{
				if (!m_strLoadBalancerUrl.EndsWith("/"))
				{
					m_strLoadBalancerUrl += "/HtmlTrLoadBalancer";
				}
				else
				{
					m_strLoadBalancerUrl += "HtmlTrLoadBalancer";
				}
			}
		}
	}

	private IHtmlTrLoadBalancer LoadBalancer
	{
		get
		{
			if (!fTriedToGetLoadBalancer)
			{
				fTriedToGetLoadBalancer = true;
				try
				{
					m_LoadBalancer = (IHtmlTrLoadBalancer)Activator.GetObject(typeof(IHtmlTrLoadBalancer), LoadBalancerUrl);
				}
				catch (Exception ex)
				{
					m_LoadBalancer = null;
					ULSEvent.eventULS5474.Send(ex.Message);
				}
			}
			return m_LoadBalancer;
		}
	}

	/// <param name="LoadBalancerLocation"></param>
	public SPTransformServer(string LoadBalancerLocation)
	{
		LoadBalancerUrl = LoadBalancerLocation;
	}

	private static bool ValidateLauncher(string strLauncher)
	{
		SPServerCollection servers = SPFarm.Local.Servers;
		bool result = false;
		try
		{
			Uri uri = new Uri(strLauncher);
			if (servers[uri.Host] != null)
			{
				result = true;
			}
		}
		catch (UriFormatException)
		{
		}
		return result;
	}

	private IHtmlTrLauncher GetHtmlTrLauncher(string strTaskName, out string strLauncher, out bool fCurrentlyRunningTask)
	{
		fCurrentlyRunningTask = false;
		strLauncher = string.Empty;
		if (LoadBalancer == null)
		{
			return null;
		}
		try
		{
			ULS.SendTraceTag(926246506u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.Medium, "{0}", "Requesting launcher from load balancer");
			strLauncher = LoadBalancer.StrGetLauncher(strTaskName);
			ULS.SendTraceTag(913586554u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.Verbose, "StrGetLauncher returned: {0}", strLauncher);
			if (strLauncher == "TransformCurrentlyRunning")
			{
				fCurrentlyRunningTask = true;
				return null;
			}
			if (string.IsNullOrEmpty(strLauncher))
			{
				return null;
			}
			if (!ValidateLauncher(strLauncher))
			{
				ULS.SendTraceTag(930493042u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.High, "StrGetLauncher returned url {0} that is not member of the farm", strLauncher);
				LoadBalancer.LauncherTaskCompleted(strLauncher, strTaskName);
				return null;
			}
			return (IHtmlTrLauncher)Activator.GetObject(typeof(IHtmlTrLauncher), strLauncher);
		}
		catch (WebException ex)
		{
			ULSEvent.eventULS5475.Send(ex.Message);
			return null;
		}
	}

	private IDocumentConversionsLauncher GetDocConvLauncher(string strTaskName, out string strLauncher, out bool fCurrentlyRunningTask)
	{
		fCurrentlyRunningTask = false;
		strLauncher = string.Empty;
		if (LoadBalancer == null)
		{
			return null;
		}
		try
		{
			ULS.SendTraceTag(926246507u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.Medium, "{0}", "Requesting launcher from load balancer");
			strLauncher = LoadBalancer.StrGetLauncher(strTaskName);
			ULS.SendTraceTag(913596721u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.Verbose, "StrGetLauncher returned: {0}", strLauncher);
			if (strLauncher == "TransformCurrentlyRunning")
			{
				fCurrentlyRunningTask = true;
				return null;
			}
			if (string.IsNullOrEmpty(strLauncher))
			{
				return null;
			}
			if (!ValidateLauncher(strLauncher))
			{
				ULS.SendTraceTag(930493043u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.High, "StrGetLauncher returned url {0} that is not member of the farm", strLauncher);
				LoadBalancer.LauncherTaskCompleted(strLauncher, strTaskName);
				return null;
			}
			return (IDocumentConversionsLauncher)Activator.GetObject(typeof(IDocumentConversionsLauncher), strLauncher);
		}
		catch (WebException ex)
		{
			ULSEvent.eventULS5476.Send(ex.Message);
			return null;
		}
	}

	/// <param name="transformerId"></param>
	/// <param name="webAppId"></param>
	/// <param name="fileBits"></param>
	/// <param name="taskName"></param>
	/// <param name="configInfo"></param>
	/// <param name="timeout"></param>
	/// <param name="fReturnFileBits"></param>
	[Obsolete("This member is obsolete.", false)]
	public CreateDCInfo ConvertFile(Guid transformerId, Guid webAppId, byte[] fileBits, string taskName, string configInfo, int timeout, bool fReturnFileBits)
	{
		SPWebService value = SPFarm.Local.Services.GetValue<SPWebService>();
		foreach (SPWebApplication webApplication in value.WebApplications)
		{
			SPWebApplication sPWebApplication = webApplication;
			if (sPWebApplication != null && sPWebApplication.Id == webAppId)
			{
				SPDocumentConverter converter = sPWebApplication.DocumentConverters.GetConverter(transformerId);
				if (converter != null)
				{
					return ConvertFile(converter.App, converter.ConvertFrom, converter.ConvertTo, fileBits, taskName, configInfo, timeout, fReturnFileBits);
				}
			}
		}
		CreateDCInfo createDCInfo = new CreateDCInfo();
		createDCInfo.ce = CreationErrorType.CE_BADINPUT;
		return createDCInfo;
	}

	internal CreateDCInfo ConvertFile(string appExe, string convertFrom, string convertTo, byte[] fileBits, string taskName, string configInfo, int timeout, bool fReturnFileBits)
	{
		CreateDCInfo createDCInfo = new CreateDCInfo();
		bool flag = false;
		string strLauncher = string.Empty;
		int num = 0;
		while (!flag && num < maxRetriesForLauncher)
		{
			try
			{
				ULS.SendTraceTag(926246508u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.Medium, "{0}", "Trying to get launcher from load balancer");
				bool fCurrentlyRunningTask;
				IDocumentConversionsLauncher docConvLauncher = GetDocConvLauncher(taskName, out strLauncher, out fCurrentlyRunningTask);
				if (fCurrentlyRunningTask)
				{
					createDCInfo.ce = CreationErrorType.CE_ALREADYRUNNING;
					return createDCInfo;
				}
				if (docConvLauncher == null)
				{
					ULS.SendTraceTag(926246509u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.High, "{0}", "Couldn't talk to Load Balancer or Launcher");
					createDCInfo.ce = CreationErrorType.CE_BACKENDUNAVAILABLE;
					return createDCInfo;
				}
				ULS.SendTraceTag(926246510u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.Medium, "{0}", "Executing method on launcher");
				createDCInfo = docConvLauncher.ConvertFile(strLauncher, appExe, convertFrom, convertTo, fileBits, taskName, configInfo, timeout, fReturnFileBits);
				flag = true;
			}
			catch (WebException)
			{
				ULS.SendTraceTag(913596725u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.High, "Removing launcher: {0}", strLauncher);
				try
				{
					ULS.SendTraceTag(926246511u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.Medium, "{0}", "Attempting to remove a dead launcher");
					LoadBalancer.LauncherTaskCompleted(strLauncher, taskName);
					LoadBalancer.UnRegisterLauncher(strLauncher);
				}
				catch (Exception ex2)
				{
					ULSEvent.eventULS5477.Send(ex2.Message);
				}
			}
			catch (Exception ex3)
			{
				ULSEvent.eventULS5478.Send(ex3.Message);
				try
				{
					LoadBalancer.LauncherTaskCompleted(strLauncher, taskName);
				}
				catch (Exception ex4)
				{
					ULSEvent.eventULS5479.Send(ex4.Message);
				}
			}
			num++;
		}
		if (!flag)
		{
			createDCInfo.ce = CreationErrorType.CE_BACKENDUNAVAILABLE;
			return createDCInfo;
		}
		return createDCInfo;
	}

	/// <param name="fileBits"></param>
	/// <param name="bt"></param>
	/// <param name="requestFile"></param>
	/// <param name="taskName"></param>
	/// <param name="timeout"></param>
	/// <param name="fReturnFileBits"></param>
	[Obsolete("This member is obsolete.", false)]
	public CreateHtmlInfo CreateHtml(byte[] fileBits, BrowserType bt, string requestFile, string taskName, int timeout, bool fReturnFileBits)
	{
		CreateHtmlInfo createHtmlInfo = new CreateHtmlInfo();
		bool flag = false;
		string strLauncher = string.Empty;
		int num = 0;
		while (!flag && num < maxRetriesForLauncher)
		{
			try
			{
				ULS.SendTraceTag(926246512u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.Medium, "{0}", "Trying to get launcher from load balancer");
				bool fCurrentlyRunningTask;
				IHtmlTrLauncher htmlTrLauncher = GetHtmlTrLauncher(taskName, out strLauncher, out fCurrentlyRunningTask);
				if (fCurrentlyRunningTask)
				{
					createHtmlInfo.ce = CreationErrorType.CE_ALREADYRUNNING;
					return createHtmlInfo;
				}
				if (htmlTrLauncher == null)
				{
					ULS.SendTraceTag(926246513u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.High, "{0}", "Couldn't talk to Load Balancer or Launcher");
					createHtmlInfo.ce = CreationErrorType.CE_BACKENDUNAVAILABLE;
					return createHtmlInfo;
				}
				ULS.SendTraceTag(926246514u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.Medium, "{0}", "Executing method on launcher");
				createHtmlInfo = htmlTrLauncher.CHICreateHtml(strLauncher, fileBits, bt, requestFile, taskName, timeout, fReturnFileBits);
				flag = true;
			}
			catch (WebException)
			{
				ULS.SendTraceTag(913596769u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.High, "Removing launcher: {0}", strLauncher);
				try
				{
					ULS.SendTraceTag(926246515u, ULSCat.msoulscat_DocConv_Communication, ULSTraceLevel.Medium, "{0}", "Attempting to remove a dead launcher");
					LoadBalancer.LauncherTaskCompleted(strLauncher, taskName);
					LoadBalancer.UnRegisterLauncher(strLauncher);
				}
				catch (Exception ex2)
				{
					ULSEvent.eventULS5480.Send(ex2.Message);
				}
			}
			catch (Exception ex3)
			{
				ULSEvent.eventULS5481.Send(ex3.Message);
				try
				{
					LoadBalancer.LauncherTaskCompleted(strLauncher, taskName);
				}
				catch
				{
				}
			}
			num++;
		}
		if (!flag)
		{
			createHtmlInfo.ce = CreationErrorType.CE_BACKENDUNAVAILABLE;
			return createHtmlInfo;
		}
		return createHtmlInfo;
	}

	/// <param name="ParentFile"></param>
	/// <param name="ChildFile"></param>
	/// <param name="User"></param>
	[Obsolete("This member is obsolete.", false)]
	public void TriggerConversionEventReceivers(SPFile ParentFile, SPFile ChildFile, SPUser User)
	{
		if (ParentFile == null || ParentFile.Files == null || ParentFile.Files.Web == null || ParentFile.Item == null || ParentFile.Item.ParentList == null || User == null)
		{
			return;
		}
		SPList parentList = ParentFile.Item.ParentList;
		ArrayList arrayList = new ArrayList(parentList.EventReceivers.Count);
		foreach (SPEventReceiverDefinition eventReceiver in parentList.EventReceivers)
		{
			if (eventReceiver.Type == SPEventReceiverType.ItemFileConverted)
			{
				arrayList.Add(eventReceiver);
			}
		}
		if (arrayList.Count != 0)
		{
			object[,] array = new object[9, arrayList.Count];
			for (int i = 0; i < arrayList.Count; i++)
			{
				SPEventReceiverDefinition sPEventReceiverDefinition2 = (SPEventReceiverDefinition)arrayList[i];
				array[0, i] = sPEventReceiverDefinition2.Assembly;
				array[1, i] = sPEventReceiverDefinition2.Class;
				array[2, i] = sPEventReceiverDefinition2.Data;
				array[3, i] = null;
				array[4, i] = null;
				array[5, i] = null;
				array[6, i] = null;
				array[7, i] = null;
				array[8, i] = null;
			}
			ItemEventReceiverParams itemEventParams = new ItemEventReceiverParams
			{
				eventType = EventReceiverType.ListItemFileConverted,
				bstrUserDisplayName = User.Name,
				bstrUserLoginName = User.LoginName,
				bstrAbsWebUrl = ParentFile.Files.Web.Url,
				bstrRelWebUrl = ParentFile.Files.Web.Url,
				bstrListTitle = ParentFile.Item.ParentList.Title,
				guidListId = ParentFile.Item.ParentList.ID,
				iListItemId = ParentFile.Item.ID,
				bstrUrlPre = new Uri(ParentFile.Files.Web.Url + '/' + ParentFile.Url).ToString()
			};
			if (ChildFile != null)
			{
				itemEventParams.bstrUrlPost = new Uri(ChildFile.Files.Web.Url + '/' + ChildFile.Url).ToString();
			}
			else
			{
				itemEventParams.bstrUrlPost = string.Empty;
			}
			SPEventManager sPEventManager = new SPEventManager();
			object receivers = array;
			byte[] userToken = User.UserToken.BinaryToken;
			sPEventManager.EnqueueItemEventReceivers(ref userToken, ref receivers, ref itemEventParams);
		}
	}
}
