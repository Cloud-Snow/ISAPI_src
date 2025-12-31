using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Cobalt;
using Microsoft.Office.OpenWebApplication;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;

namespace Microsoft.SharePoint.Utilities;

internal class StsPropertiesRequestProcessor : RequestProcessor
{
	private SPFile m_spFile;

	public SPFile SpFile
	{
		get
		{
			return m_spFile;
		}
		set
		{
			m_spFile = value;
		}
	}

	public override bool HandlesRequest(Request request)
	{
		return request.RequestCategory == RequestCategory.Properties;
	}

	protected override void OnExecuteRequest(Request request)
	{
		if (request is PropertyGetRequest)
		{
			HandleGetRequest((PropertyGetRequest)request);
			return;
		}
		if (request is PropertyEnumerateRequest)
		{
			HandleEnumerateRequest((PropertyEnumerateRequest)request);
			return;
		}
		throw new ErrorException(new Error(ErrorValue.RequestNotSupported));
	}

	private void HandleGetRequest(PropertyGetRequest getRequest)
	{
		using (new SPMonitoredScope("StsPropertiesRequestProcessor: HandleGetRequest", 15000u, new SPSqlQueryCounter()))
		{
			getRequest.Output = new PropertyGetRequest.OutputType
			{
				Values = new Dictionary<string, string>()
			};
			long accessTokenTtl = 0L;
			string querySignature = null;
			foreach (string propertyId in getRequest.Input.PropertyIds)
			{
				if (!SPGlobal.IsSPO && !SPFarm.CheckFlag(ServerDebugFlags.EnableRealTimeTypingInOnPrem))
				{
					continue;
				}
				switch (propertyId)
				{
				case "RealtimeTypingEndpointUrl":
					getRequest.Output.Values[propertyId] = GetRealtimeChannelUrl();
					break;
				case "DocumentAccessToken":
					if (querySignature == null)
					{
						GetDocumentAccessToken(out querySignature, out accessTokenTtl);
					}
					getRequest.Output.Values[propertyId] = querySignature;
					break;
				case "DocumentAccessTokenTtl":
					if (querySignature == null)
					{
						GetDocumentAccessToken(out querySignature, out accessTokenTtl);
					}
					getRequest.Output.Values[propertyId] = accessTokenTtl.ToString(CultureInfo.InvariantCulture);
					break;
				}
			}
			getRequest.SetCompletedSuccessfully();
		}
	}

	private string GetRealtimeChannelUrl()
	{
		string extension = Path.GetExtension(m_spFile.Name);
		WopiAction wopiAction = SPWOPIHost.GetWopiAction(extension, string.Empty, SPWOPIAction.RealTimeService);
		if (wopiAction == WopiAction.View)
		{
			ULS.SendTraceTag(7968839u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Unexpected, "No WOPI action found for RTC");
			throw new ErrorException(ErrorValue.PropertyNotFound);
		}
		ActionEntry actionEntry = SPWOPIHost.DiscoveryActionEntries.Find(ActionEntry.FindUniqueActionEntry(SPWOPIHost.GetWOPIZone(), wopiAction, extension, ""));
		if (actionEntry == null)
		{
			ULS.SendTraceTag(7968840u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Unexpected, "No action entry found for RTC");
			throw new ErrorException(ErrorValue.PropertyNotFound);
		}
		return actionEntry.UrlSrc;
	}

	private void GetDocumentAccessToken(out string querySignature, out long accessTokenTtl)
	{
		try
		{
			SPWOPIHost.GetQuerySignature(m_spFile, out querySignature, out accessTokenTtl);
		}
		catch (NotSupportedException)
		{
			ULS.SendTraceTag(7968841u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Unexpected, "Failed to generate QuerySignature");
			throw new ErrorException(ErrorValue.PropertyNotFound);
		}
	}

	private void HandleEnumerateRequest(PropertyEnumerateRequest enumerateRequest)
	{
		throw new ErrorException(new Error(ErrorValue.RequestNotSupported));
	}
}
