using System;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicrofeedContext
{
	private const string InternalContextKey = "_Microsoft.Office.Server.SPMicrofeedContext_";

	public static Microsoft.Office.Server.Microfeed.SPMicrofeedContext Current => GetContext();

	public static Microsoft.Office.Server.Microfeed.SPMicrofeedContext CurrentOrThrow
	{
		get
		{
			Microsoft.Office.Server.Microfeed.SPMicrofeedContext context = GetContext();
			if (context == null)
			{
				throw new NotSupportedException();
			}
			return context;
		}
	}

	internal string AuthenticatedUserAccountName { get; private set; }

	internal Uri MySiteHostUrl { get; private set; }

	internal SPServiceContext ServiceContext { get; private set; }

	public static Microsoft.Office.Server.Microfeed.SPMicrofeedContext GetContext()
	{
		return SetContext(null, HttpContext.Current, SPServiceContext.Current);
	}

	public static Microsoft.Office.Server.Microfeed.SPMicrofeedContext SetContext(HttpContext caller)
	{
		return SetContext(null, caller, SPServiceContext.Current);
	}

	public static Microsoft.Office.Server.Microfeed.SPMicrofeedContext SetContext(UserProfile profile)
	{
		return SetContext(profile, HttpContext.Current, SPServiceContext.Current);
	}

	public static Microsoft.Office.Server.Microfeed.SPMicrofeedContext SetContext(SPServiceContext serviceContext)
	{
		return SetContext(null, HttpContext.Current, serviceContext);
	}

	public static Microsoft.Office.Server.Microfeed.SPMicrofeedContext SetContext(UserProfile profile, SPServiceContext serviceContext)
	{
		return SetContext(profile, HttpContext.Current, serviceContext);
	}

	public static Microsoft.Office.Server.Microfeed.SPMicrofeedContext SetContext(UserProfile userProfile, HttpContext caller, SPServiceContext context)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedContext sPMicrofeedContext = null;
		if (!SPThreadContext.Items.Contains("_Microsoft.Office.Server.SPMicrofeedContext_"))
		{
			sPMicrofeedContext = new Microsoft.Office.Server.Microfeed.SPMicrofeedContext(userProfile, caller, context);
			SPThreadContext.Set("_Microsoft.Office.Server.SPMicrofeedContext_", sPMicrofeedContext);
		}
		else
		{
			sPMicrofeedContext = (Microsoft.Office.Server.Microfeed.SPMicrofeedContext)SPThreadContext.Get("_Microsoft.Office.Server.SPMicrofeedContext_");
			sPMicrofeedContext.Initialize(userProfile, caller, context);
		}
		return sPMicrofeedContext;
	}

	internal SPMicrofeedContext(UserProfile userProfile = null, HttpContext caller = null, SPServiceContext serviceContext = null)
	{
		Initialize(userProfile, caller, serviceContext);
	}

	private void Initialize(UserProfile userProfile, HttpContext caller, SPServiceContext serviceContext)
	{
		if (userProfile != null)
		{
			AuthenticatedUserAccountName = userProfile.AccountName;
		}
		else if (caller != null)
		{
			AuthenticatedUserAccountName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUserName();
		}
		if (serviceContext != null)
		{
			ServiceContext = serviceContext;
		}
		if (ServiceContext == null)
		{
			ServiceContext = SPServiceContext.Current;
		}
		SetMySiteHostForContext();
	}

	private void SetMySiteHostForContext()
	{
		try
		{
			UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader(ServiceContext).GetUserProfileManager();
			if (userProfileManager != null)
			{
				MySiteHostUrl = new Uri(userProfileManager.MySiteHostUrl);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1434339u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedContext.SetMySiteHostForContext failed {0}", ex.ToString());
		}
	}
}
