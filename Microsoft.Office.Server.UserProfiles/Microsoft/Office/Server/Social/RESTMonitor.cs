using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Social;

internal class RESTMonitor : IDisposable
{
	private static int MaxURLDispalyLength = 60;

	private string m_scopeName;

	private Microsoft.Office.Server.Social.RESTMonitorType m_MonitorType;

	private SPMonitoredScope m_monitoredScope;

	public string Name
	{
		get
		{
			return m_scopeName;
		}
		set
		{
			m_monitoredScope.Name = (m_scopeName = value);
		}
	}

	public string RequestHttpMethod
	{
		get
		{
			if (HttpContext.Current != null || HttpContext.Current.Request != null)
			{
				return HttpContext.Current.Request.HttpMethod;
			}
			throw new SocialRestInternalServerErrorException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_CannotGetRequestProperty, "HttpMethod", m_scopeName));
		}
	}

	public bool IsAuthenticated
	{
		get
		{
			if (HttpContext.Current != null || HttpContext.Current.Request != null)
			{
				return HttpContext.Current.Request.IsAuthenticated;
			}
			throw new SocialRestInternalServerErrorException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_CannotGetRequestProperty, "IsAuthenticated", m_scopeName));
		}
	}

	public RESTMonitor(string name)
		: this(name, Microsoft.Office.Server.Social.RESTMonitorType.Default)
	{
	}

	public string RequestHeader(string header)
	{
		if (HttpContext.Current != null || HttpContext.Current.Request != null)
		{
			return HttpContext.Current.Request.Headers[header].ToString();
		}
		throw new SocialRestInternalServerErrorException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_CannotGetRequestProperty, header, m_scopeName));
	}

	public bool IsPassthruResource(string inResource)
	{
		checked
		{
			if (HttpContext.Current != null || HttpContext.Current.Request != null)
			{
				string thisResourceNoArgs = inResource + '/';
				string thisResourceWithArgs = inResource + '(';
				string endArg = ")/";
				int SegmentCount = 0;
				bool bDanglingArg = false;
				List<string> list = new List<string>(HttpContext.Current.Request.Url.Segments);
				var list2 = (from Segment in list.Where(delegate(string Segment)
					{
						SegmentCount++;
						string text = UrlUtility.EnsureTrailingSlash(Segment);
						if (bDanglingArg)
						{
							if (text.EndsWith(endArg, StringComparison.OrdinalIgnoreCase))
							{
								bDanglingArg = false;
								return true;
							}
							return false;
						}
						if (text.StartsWith(thisResourceNoArgs, StringComparison.OrdinalIgnoreCase))
						{
							return true;
						}
						if (text.StartsWith(thisResourceWithArgs, StringComparison.OrdinalIgnoreCase))
						{
							if (text.EndsWith(endArg, StringComparison.OrdinalIgnoreCase))
							{
								return true;
							}
							bDanglingArg = true;
							return false;
						}
						return false;
					})
					select new { Segment, SegmentCount }).ToList();
				int index = ((list2.Count != 0) ? (list2.Count - 1) : 0);
				int segmentCount = list2.ElementAt(index).SegmentCount;
				if (segmentCount < list.Count)
				{
					return true;
				}
				return false;
			}
			throw new SocialRestInternalServerErrorException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_CannotGetRequestProperty, "IsPassthruResource", m_scopeName));
		}
	}

	public bool IsParentChildResource(string ParentResource, string ChildResource)
	{
		checked
		{
			if (HttpContext.Current != null || HttpContext.Current.Request != null)
			{
				string ParentResourceNoArgs = ParentResource + '/';
				string ParentResourceWithArgs = ParentResource + '(';
				int SegmentCount = 0;
				List<string> list = new List<string>(HttpContext.Current.Request.Url.Segments);
				var list2 = (from Segment in list.Where(delegate(string Segment)
					{
						SegmentCount++;
						return (Segment.StartsWith(ParentResourceNoArgs, StringComparison.OrdinalIgnoreCase) || Segment.StartsWith(ParentResourceWithArgs, StringComparison.OrdinalIgnoreCase)) ? true : false;
					})
					select new { Segment, SegmentCount }).ToList();
				if (list2.Count != 1)
				{
					return false;
				}
				int num = list2.ElementAt(0).SegmentCount - 1;
				if (num >= list.Count)
				{
					return false;
				}
				int index = num + 1;
				string text = list[index];
				string value = ChildResource + '/';
				string value2 = ChildResource + '(';
				if (text.Equals(ChildResource, StringComparison.OrdinalIgnoreCase) || text.StartsWith(value, StringComparison.OrdinalIgnoreCase) || text.StartsWith(value2, StringComparison.OrdinalIgnoreCase))
				{
					return true;
				}
				return false;
			}
			throw new SocialRestInternalServerErrorException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_CannotGetRequestProperty, "IsParentChildResource", m_scopeName));
		}
	}

	public RESTMonitor(string name, Microsoft.Office.Server.Social.RESTMonitorType MonitorType)
	{
		m_scopeName = name;
		m_MonitorType = MonitorType;
		if (MonitorType == Microsoft.Office.Server.Social.RESTMonitorType.Default || HttpContext.Current == null || HttpContext.Current.Request == null || HttpContext.Current.Request.Url == null || HttpContext.Current.Request.RawUrl == null)
		{
			m_monitoredScope = new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "RESTMonitor: {0}", new object[1] { name }));
			ULS.SendTraceTag(2114949u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, m_monitoredScope.Name);
			return;
		}
		switch (m_MonitorType)
		{
		case Microsoft.Office.Server.Social.RESTMonitorType.RootResource:
		{
			int num2 = Math.Min(HttpContext.Current.Request.Url.AbsoluteUri.Length, MaxURLDispalyLength);
			m_monitoredScope = new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "RESTMonitor: {0}: HTTP_{1} [{2}]{3} ContentLength=[{4}]", name, HttpContext.Current.Request.HttpMethod, HttpContext.Current.Request.Url.AbsoluteUri.Substring(0, num2), (HttpContext.Current.Request.Url.AbsoluteUri.Length > num2) ? "..." : "", HttpContext.Current.Request.ContentLength));
			ULS.SendTraceTag(2114950u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, m_monitoredScope.Name);
			break;
		}
		case Microsoft.Office.Server.Social.RESTMonitorType.RelativeResource:
		{
			int num = Math.Min(HttpContext.Current.Request.RawUrl.Length, MaxURLDispalyLength);
			m_monitoredScope = new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "RESTMonitor: {0}: HTTP_{1} [{2}] {3}", name, HttpContext.Current.Request.HttpMethod, HttpContext.Current.Request.RawUrl.Substring(0, num), (HttpContext.Current.Request.RawUrl.Length > num) ? "..." : ""));
			ULS.SendTraceTag(2114951u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, m_monitoredScope.Name);
			break;
		}
		case Microsoft.Office.Server.Social.RESTMonitorType.ChildResource:
			m_monitoredScope = new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "RESTMonitor: {0}: HTTP_{1}", new object[2]
			{
				name,
				HttpContext.Current.Request.HttpMethod
			}));
			ULS.SendTraceTag(2114952u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, m_monitoredScope.Name);
			break;
		}
	}

	public void Dispose()
	{
		m_monitoredScope.Dispose();
	}
}
