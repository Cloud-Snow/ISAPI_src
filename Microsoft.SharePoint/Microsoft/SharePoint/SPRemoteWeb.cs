using System;
using System.Globalization;
using System.IO;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[ClientCallableType(Name = "RemoteWeb", ServerTypeId = "{E31F488B-8615-4434-87A8-381B3AF1EE3B}", IsBeta = true)]
public class SPRemoteWeb
{
	private SPWeb m_web;

	[ClientCallableProperty]
	public bool CanSendEmail
	{
		get
		{
			if (m_web != null)
			{
				return SPUtility.IsEmailServerSet(m_web);
			}
			throw new InvalidOperationException();
		}
	}

	[ClientCallableProperty]
	public bool ShareByEmailEnabled
	{
		get
		{
			if (m_web != null && m_web.Site != null)
			{
				return m_web.Site.ShareByEmailEnabled;
			}
			throw new InvalidOperationException();
		}
	}

	[ClientCallableProperty]
	public bool ShareByLinkEnabled
	{
		get
		{
			if (m_web != null && m_web.Site != null)
			{
				return m_web.Site.ShareByLinkEnabled;
			}
			throw new InvalidOperationException();
		}
	}

	[ClientCallableMethod]
	public SPRemoteWeb(string requestUrl)
	{
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		bool flag = false;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPRemoteWeb.Constructor", TaggingUtilities.ReserveTag(6046336u), TaggingUtilities.ReserveTag(6046337u), TaggingUtilities.ReserveTag(6046338u));
		try
		{
			if (!string.IsNullOrEmpty(requestUrl))
			{
				if (!SPUtility.CheckSPMountPointSecurity(bThrow: true, bAllowPointPublishingSites: true))
				{
					return;
				}
				string key = GenerateCacheKey(requestUrl);
				m_web = SPContext.Current.GetCachedWeb(key);
				if (m_web == null)
				{
					sPSite = new SPSite(requestUrl);
					if (SPContext.Current.Site != null)
					{
						SPSiteSubscription.AreSubscriptionsCompatible(SPContext.Current.Site, sPSite, bThrowIfNotCompatible: true);
					}
					sPWeb = sPSite.OpenWeb();
					SPContext.Current.CacheWeb(key, sPWeb);
					SPContext.Current.RegisterForDisposal(sPSite);
					m_web = sPWeb;
				}
				sPReliabilityMonitor.Success();
				flag = true;
				return;
			}
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046339u), "SPRemoteWeb.Constructor:NullOrEmptyUrl");
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "StringNullOrEmptyMessage", "requestUrl"), "requestUrl");
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
		finally
		{
			if (!flag)
			{
				m_web = null;
				sPWeb?.Dispose();
				sPSite?.Dispose();
			}
		}
	}

	internal static string GenerateCacheKey(string requestUrl)
	{
		return "7B9F198A-8AC3-4BD0-86FE-3DB3079129C0_SPRemoteWeb_" + requestUrl;
	}

	[ClientCallableMethod]
	public SPFile GetFileByServerRelativeUrl(string serverRelativeFileUrl)
	{
		if (m_web != null)
		{
			return m_web.GetFile(serverRelativeFileUrl);
		}
		throw new InvalidOperationException();
	}

	[ClientCallableMethod]
	public SPList GetListById(Guid listGuid)
	{
		if (m_web != null)
		{
			return m_web.Lists[listGuid];
		}
		throw new InvalidOperationException();
	}

	[ClientCallableMethod]
	public SPList GetListByServerRelativeUrl(string serverRelativeUrl)
	{
		if (m_web != null)
		{
			return m_web.GetList(serverRelativeUrl);
		}
		throw new InvalidOperationException();
	}

	[ClientCallableExceptionConstraint(FixedId = "ServerRelativeUrlDoesntCorrespondToFolder", Condition = "serverRelativeUrl doesn't correspond to a folder", ErrorType = typeof(FileNotFoundException), ErrorCode = -2147024894)]
	[ClientCallableMethod(Name = "GetFolderByServerRelativeUrl", CacheReturnValue = true, CaseInsensitiveCache = true, OperationType = OperationType.Read, ReturnObjectIdentity = true)]
	public SPFolder GetFolderByServerRelativeUrl([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string serverRelativeUrl)
	{
		if (m_web != null)
		{
			return m_web.GetFolder(serverRelativeUrl);
		}
		throw new InvalidOperationException();
	}

	[ClientCallableExceptionConstraint(FixedId = "OutOfRange", ErrorType = typeof(ArgumentOutOfRangeException), Condition = "The specified groupId value does not match a valid SharePoint Group object.")]
	[ClientCallableMethod]
	public SPGroup GetGroupById(int groupId)
	{
		if (m_web != null)
		{
			if (groupId < 0)
			{
				SPUtility.ThrowArgumentExceptionWithTraceTag(6902731u, ULSCat.msoulscat_WSS_General, "groupId", typeof(ArgumentOutOfRangeException));
			}
			return m_web.SiteGroups.GetByID(groupId);
		}
		throw new InvalidOperationException();
	}

	internal ObjectSharingContext GetObjectSharingContext(SharingInput input)
	{
		if (m_web != null)
		{
			SPReliabilityMonitorBase.WriteStartTag(6907905u, "Get remote object sharing context", null, default(Guid), SPLogType.Diagnostic);
			return SPWeb.GetObjectSharingContextInternal(input);
		}
		throw new InvalidOperationException();
	}
}
