using System.Security.Principal;
using System.Threading;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.SocialData;

internal class UserProfileServiceHandler
{
	private static string s_contextItemKey = "UserProfileServiceHandler";

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_upaProxy;

	private bool? m_isUserProfileServiceAvailable;

	private bool? m_canUseSocialFeature;

	private SPServiceContext ServiceContext { get; set; }

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy UPAProxy
	{
		get
		{
			if (m_upaProxy == null && ServiceContext != null)
			{
				m_upaProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(ServiceContext);
			}
			return m_upaProxy;
		}
	}

	public bool IsAnonymousAccess
	{
		get
		{
			IPrincipal currentPrincipal = Thread.CurrentPrincipal;
			if (currentPrincipal != null && currentPrincipal.Identity != null && currentPrincipal.Identity.IsAuthenticated)
			{
				return false;
			}
			return true;
		}
	}

	public bool IsUserProfileServiceAvailable
	{
		get
		{
			if (!m_isUserProfileServiceAvailable.HasValue)
			{
				if (UPAProxy != null && Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IsAvailable(ServiceContext))
				{
					m_isUserProfileServiceAvailable = true;
				}
				else
				{
					m_isUserProfileServiceAvailable = false;
				}
			}
			return m_isUserProfileServiceAvailable.Value;
		}
	}

	public bool CanUseSocialFeature
	{
		get
		{
			if (!m_canUseSocialFeature.HasValue)
			{
				if (UPAProxy != null && UPAProxy.CheckUserAccess(ServiceContext, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseSocialFeatures))
				{
					m_canUseSocialFeature = true;
				}
				else
				{
					m_canUseSocialFeature = false;
				}
			}
			return m_canUseSocialFeature.Value;
		}
	}

	private UserProfileServiceHandler(SPServiceContext serviceContext)
	{
		ServiceContext = serviceContext;
	}

	public static Microsoft.Office.Server.SocialData.UserProfileServiceHandler GetHandler(HttpContext context)
	{
		Microsoft.Office.Server.SocialData.UserProfileServiceHandler userProfileServiceHandler = context.Items[s_contextItemKey] as Microsoft.Office.Server.SocialData.UserProfileServiceHandler;
		if (userProfileServiceHandler == null)
		{
			SPServiceContext context2 = SPServiceContext.GetContext(context);
			userProfileServiceHandler = new Microsoft.Office.Server.SocialData.UserProfileServiceHandler(context2);
			context.Items[s_contextItemKey] = userProfileServiceHandler;
		}
		return userProfileServiceHandler;
	}
}
