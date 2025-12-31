using System;
using System.Globalization;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal abstract class SPS2SAppExecutionContextBase : IDisposable
{
	protected Uri m_url;

	protected bool m_initialized;

	protected bool m_isLocal;

	protected bool m_doNotAutoElevate;

	private bool m_isAppOnly;

	private bool m_useAuthorityOnlyRouting;

	private SPUserToken m_userToken;

	protected Microsoft.Office.Server.UserProfiles.IClientAppInterface m_app;

	protected ClientContext m_clientContext;

	protected SPServiceContext m_serviceContext;

	public string DisplayValue
	{
		get
		{
			if (!m_isLocal)
			{
				return "Remote";
			}
			return "Local";
		}
	}

	public bool IsAppOnly
	{
		get
		{
			return m_isAppOnly;
		}
		set
		{
			m_isAppOnly = value;
		}
	}

	internal bool DoNotAutoElevate
	{
		get
		{
			return m_doNotAutoElevate;
		}
		set
		{
			m_doNotAutoElevate = value;
		}
	}

	public Uri Url => m_url;

	public SPUserToken UserToken
	{
		get
		{
			return m_userToken;
		}
		set
		{
			m_userToken = value;
		}
	}

	public bool UseAuthorityOnlyRouting
	{
		get
		{
			return m_useAuthorityOnlyRouting;
		}
		set
		{
			m_useAuthorityOnlyRouting = value;
		}
	}

	public ClientContext ClientContext
	{
		get
		{
			if (m_clientContext == null)
			{
				Uri requestUri = m_url;
				if (m_useAuthorityOnlyRouting)
				{
					requestUri = new Uri(m_url.GetLeftPart(UriPartial.Authority));
				}
				requestUri = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(requestUri, SPUrlZone.Default);
				m_clientContext = Microsoft.Office.Server.UserProfiles.SPS2SAppContext.Current.GetClientContext(requestUri, m_isAppOnly, m_serviceContext, m_userToken);
			}
			return m_clientContext;
		}
	}

	internal SPServiceContext ServiceContext => m_serviceContext;

	public bool IsLocal
	{
		get
		{
			EnsureInitialized();
			return m_isLocal;
		}
	}

	public bool IsRemote => !IsLocal;

	public void Impersonate(SPServiceContext context, SPUserToken userToken)
	{
		if (m_initialized)
		{
			throw new InvalidOperationException();
		}
		m_serviceContext = context;
		m_userToken = userToken;
	}

	public bool ForceRemote()
	{
		EnsureInitialized();
		m_initialized = true;
		m_isLocal = false;
		return m_isLocal;
	}

	protected SPS2SAppExecutionContextBase(bool appOnly = false)
		: this(SPServiceContext.Current, null, appOnly)
	{
	}

	protected SPS2SAppExecutionContextBase(SPServiceContext serviceContext, SPUserToken userToken, bool appOnly = false)
	{
		m_isAppOnly = appOnly;
		m_userToken = userToken;
		m_serviceContext = serviceContext;
		m_isAppOnly = false;
		m_isLocal = true;
	}

	public virtual T GetApplication<T>(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy policy) where T : Microsoft.Office.Server.UserProfiles.IClientAppInterface, new()
	{
		if (policy == Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionPolicy.Block && !Microsoft.Office.Server.UserProfiles.SPS2SAppContext.HasFullControl)
		{
			string localizedString = SPUtility.GetLocalizedString("$Resources:osrvcore,SPS2SAppException_AppS2SPolicyViolationException", null, checked((uint)CultureInfo.CurrentUICulture.LCID));
			throw new SPS2SAppResourcePolicyException(localizedString);
		}
		return GetApplication<T>();
	}

	public virtual T GetApplication<T>() where T : Microsoft.Office.Server.UserProfiles.IClientAppInterface, new()
	{
		if (m_app == null)
		{
			m_app = new T();
			m_app.SetContext(this);
		}
		return (T)m_app;
	}

	public abstract void EnsureInitialized();

	protected virtual void OnAfterInitialized()
	{
	}

	protected void ThrowIfUninitialized()
	{
		if (!m_initialized)
		{
			throw new Microsoft.Office.Server.UserProfiles.SPS2SAppContextException(SPUtility.GetLocalizedString("$Resources:osrvcore,SPS2SAppException_ExecutionContextNull", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		}
	}

	protected void ThrowIfRemoteOrUninitialized()
	{
		ThrowIfUninitialized();
		if (!m_isLocal)
		{
			throw new Microsoft.Office.Server.UserProfiles.SPS2SAppContextException(SPUtility.GetLocalizedString("$Resources:osrvcore,SPS2SAppException_InvalidLocalityOperation", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		}
	}

	public virtual void Dispose()
	{
		if (m_clientContext != null)
		{
			m_clientContext.Dispose();
		}
	}

	public virtual string GetExceptionLogText(Exception e)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0} execution failed; Exception: {1}", new object[2] { DisplayValue, e.Message });
	}

	public virtual string GetExceptionLogText(Exception e, string errorDescription, params object[] arguments)
	{
		errorDescription = string.Format(CultureInfo.InvariantCulture, errorDescription, arguments);
		return string.Format(CultureInfo.InvariantCulture, "{0} execution failed; {1}: Exception: {2}", new object[3] { DisplayValue, errorDescription, e.Message });
	}
}
