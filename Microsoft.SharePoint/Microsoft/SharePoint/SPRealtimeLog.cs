using System;
using System.Collections.Generic;
using System.Globalization;
using System.Web.Script.Serialization;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.WindowsAzure.Storage;
using Microsoft.WindowsAzure.Storage.Queue;

namespace Microsoft.SharePoint;

internal class SPRealtimeLog
{
	private CloudQueue _queue;

	private CloudQueue _queueDebug;

	public SPRealtimeLog(string uri)
	{
		AddQueue(uri);
	}

	public SPRealtimeLog(string uri, string debugUri)
	{
		AddQueue(uri);
		AddDebugQueue(debugUri);
	}

	internal void AddQueue(string uri)
	{
		//IL_0010: Unknown result type (might be due to invalid IL or missing references)
		//IL_001a: Expected O, but got Unknown
		if (string.IsNullOrEmpty(uri))
		{
			return;
		}
		try
		{
			_queue = new CloudQueue(new Uri(uri));
			_queue.CreateIfNotExists((QueueRequestOptions)null, (OperationContext)null);
		}
		catch (Exception ex)
		{
			_queue = null;
			ULS.SendTraceTag(6842390u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Exception from Azure accesssing queue {0}, Exception: " + ex.Message, uri);
			throw new ArgumentException("Azure Exception accssing uri: " + uri, "Exception: " + ex.Message);
		}
	}

	internal void AddDebugQueue(string debugQueue)
	{
		//IL_0020: Unknown result type (might be due to invalid IL or missing references)
		//IL_002a: Expected O, but got Unknown
		if (string.IsNullOrEmpty(debugQueue))
		{
			_queueDebug = null;
		}
		else if (_queueDebug == null)
		{
			try
			{
				_queueDebug = new CloudQueue(new Uri(debugQueue));
				_queueDebug.CreateIfNotExists((QueueRequestOptions)null, (OperationContext)null);
			}
			catch (Exception ex)
			{
				_queueDebug = null;
				ULS.SendTraceTag(7676000u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Exception from Azure accesssing debug queue {0}, Exception: " + ex.Message, debugQueue);
			}
		}
	}

	internal void AddReportToQueueCore(Dictionary<string, string> kvp, bool debugOnly)
	{
		//IL_0048: Unknown result type (might be due to invalid IL or missing references)
		//IL_004e: Expected O, but got Unknown
		//IL_00a9: Unknown result type (might be due to invalid IL or missing references)
		//IL_00af: Expected O, but got Unknown
		if (kvp.Count == 0 || (_queue == null && _queueDebug == null))
		{
			return;
		}
		try
		{
			kvp["CorrelationId"] = ULS.CorrelationGetVisibleID().ToString();
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			string text = javaScriptSerializer.Serialize(kvp);
			CloudQueueMessage val = new CloudQueueMessage(text);
			if (_queue != null && !debugOnly)
			{
				_queue.AddMessage(val, (TimeSpan?)null, (TimeSpan?)null, (QueueRequestOptions)null, (OperationContext)null);
			}
			if (_queueDebug != null)
			{
				if (kvp.ContainsKey("Message"))
				{
					kvp["Message"] = "Removed due to PII";
				}
				text = javaScriptSerializer.Serialize(kvp);
				val = new CloudQueueMessage(text);
				_queueDebug.AddMessage(val, (TimeSpan?)null, (TimeSpan?)null, (QueueRequestOptions)null, (OperationContext)null);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7877086u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Exception from Azure adding message to queue, Exception: {0}", ex.Message);
		}
	}

	internal void AddReportToQueue(Dictionary<string, string> kvp)
	{
		AddReportToQueueCore(kvp, debugOnly: false);
	}

	internal void AddReportToDebugQueue(Dictionary<string, string> kvp)
	{
		AddReportToQueueCore(kvp, debugOnly: true);
	}

	internal void RealtimeReport(string label, string verbose, params object[] data)
	{
		if (_queue != null || _queueDebug != null)
		{
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			dictionary.Add("Label", label);
			if (!string.IsNullOrEmpty(verbose))
			{
				string value = string.Format(CultureInfo.InvariantCulture, verbose, data);
				dictionary.Add("Verbose", value);
			}
			int num = 0;
			foreach (object obj in data)
			{
				string value2 = string.Format(CultureInfo.InvariantCulture, "{0}", new object[1] { obj });
				dictionary.Add(num.ToString(CultureInfo.InvariantCulture), value2);
				num++;
			}
			AddReportToQueue(dictionary);
		}
	}
}
