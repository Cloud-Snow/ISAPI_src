using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialRestFollowingManager", ServerTypeId = "2892E6D4-16DA-47BF-A33F-A3C8942503CF", ObjectUrlPathPropertyName = "Microsoft.Office.Server.Social.SocialRestResourceUrlPath.GetUrlPath")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPSocialRestFollowingManager
{
	public SPSocialFollowingManager SocialFollowingManager { get; set; }

	public bool IsMyResource { get; set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialActor SocialActor { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri MyFollowedDocumentsUri { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri MyFollowedSitesUri { get; internal set; }

	[ClientCallableProperty(Name = "FollowedDocumentsUri", SetProperty = false, ExcludeFromDefaultRetrieve = true)]
	public Uri FollowedDocumentsUri => SocialFollowingManager.FollowedDocumentsUri;

	[ClientCallableProperty(Name = "FollowedSitesUri", SetProperty = false, ExcludeFromDefaultRetrieve = true)]
	public Uri FollowedSitesUri => SocialFollowingManager.FollowedSitesUri;

	[ClientCallable]
	public SPSocialRestFollowingManager()
	{
		try
		{
			using Microsoft.Office.Server.Social.RESTMonitor rESTMonitor = new Microsoft.Office.Server.Social.RESTMonitor("SPSocialRestFollowingManager", Microsoft.Office.Server.Social.RESTMonitorType.RootResource);
			if (!rESTMonitor.IsAuthenticated)
			{
				throw new SocialRestUnauthorizedException();
			}
			SocialFollowingManager = new SPSocialFollowingManager();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2233882u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFollowingManager.CTOR Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	public SPSocialRestFollowingManager(SPSocialFollowingManager socialFollowingManager)
	{
		try
		{
			using Microsoft.Office.Server.Social.RESTMonitor rESTMonitor = new Microsoft.Office.Server.Social.RESTMonitor("SPSocialRestFollowingManager", Microsoft.Office.Server.Social.RESTMonitorType.RootResource);
			if (!rESTMonitor.IsAuthenticated)
			{
				throw new SocialRestUnauthorizedException();
			}
			SocialFollowingManager = socialFollowingManager;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2233883u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFollowingManager.CTOR2 Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "My", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestFollowingManager My()
	{
		try
		{
			using Microsoft.Office.Server.Social.RESTMonitor rESTMonitor = new Microsoft.Office.Server.Social.RESTMonitor("My Resource", Microsoft.Office.Server.Social.RESTMonitorType.RelativeResource);
			IsMyResource = true;
			if (!rESTMonitor.IsPassthruResource("My"))
			{
				SPSocialFeedManager sPSocialFeedManager = new SPSocialFeedManager();
				SocialActor = sPSocialFeedManager.Owner;
				MyFollowedDocumentsUri = FollowedDocumentsUri;
				MyFollowedSitesUri = FollowedSitesUri;
			}
			return this;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2233884u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFollowingManager.My Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "Followed", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialActor[] Followed([ClientCallableParameter(Name = "types", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialActorTypes types)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("Followed Resource", Microsoft.Office.Server.Social.RESTMonitorType.RootResource))
			{
				EnsureIsMyResource(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_ResourceNotFound, "Followed"));
				return SocialFollowingManager.GetFollowed(types);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2233885u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFollowingManager.Followed Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "FollowedCount", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public int FollowedCount([ClientCallableParameter(Name = "types", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialActorTypes types)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("FollowedCount Resource", Microsoft.Office.Server.Social.RESTMonitorType.RootResource))
			{
				EnsureIsMyResource(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_ResourceNotFound, "FollowedCount"));
				return SocialFollowingManager.GetFollowedCount(types);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2233886u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFollowingManager.FollowedCount Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "Followers", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialActor[] Followers()
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("Followers Resource", Microsoft.Office.Server.Social.RESTMonitorType.RootResource))
			{
				EnsureIsMyResource(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_ResourceNotFound, "Followers"));
				return SocialFollowingManager.GetFollowers();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2233887u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFollowingManager.Followers Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "Suggestions", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialActor[] Suggestions()
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("Suggestions Resource", Microsoft.Office.Server.Social.RESTMonitorType.RootResource))
			{
				EnsureIsMyResource(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_ResourceNotFound, "Suggestions"));
				return SocialFollowingManager.GetSuggestions();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2233888u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFollowingManager.Suggestions Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "Follow", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialFollowResult Follow([ClientCallableParameter(Name = "actor", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialActorInfo actor)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("Follow Resource", Microsoft.Office.Server.Social.RESTMonitorType.RootResource))
			{
				if (actor == null)
				{
					throw new SocialRestServerObjectNullReferenceException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_MissingArgument, "actor"));
				}
				return SocialFollowingManager.Follow(actor);
			}
		}
		catch (UserNotFoundException ex)
		{
			ULS.SendTraceTag(2421716u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPSocialRestFollowingManager.Follow:UserNotFoundException:[{0}]", ex.ToString());
			throw new SociaRestUserNotFoundException(StringResourceManager.GetString(LocStringId.Social_RestException_UserNotFound));
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2233889u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFollowingManager.Follow Resource Exception:[{0}]", ex2.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "StopFollowing", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public void StopFollowing([ClientCallableParameter(Name = "actor", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialActorInfo actor)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("StopFollowing Resource", Microsoft.Office.Server.Social.RESTMonitorType.RootResource))
			{
				if (actor == null)
				{
					throw new SocialRestServerObjectNullReferenceException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_MissingArgument, "actor"));
				}
				SocialFollowingManager.StopFollowing(actor);
			}
		}
		catch (UserNotFoundException ex)
		{
			ULS.SendTraceTag(2421717u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPSocialRestFollowingManager.Follow:UserNotFoundException:[{0}]", ex.ToString());
			throw new SociaRestUserNotFoundException(StringResourceManager.GetString(LocStringId.Social_RestException_UserNotFound));
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2233890u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFollowingManager.StopFollowing Resource Exception:[{0}]", ex2.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "IsFollowed", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public bool IsFollowed([ClientCallableParameter(Name = "actor", RESTfulParameterSource = RESTfulParameterSource.Path)] SPSocialActorInfo actor)
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("StopFollowing Resource", Microsoft.Office.Server.Social.RESTMonitorType.RootResource))
			{
				if (actor == null)
				{
					throw new SocialRestServerObjectNullReferenceException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_MissingArgument, "actor"));
				}
				return SocialFollowingManager.IsFollowed(actor);
			}
		}
		catch (UserNotFoundException ex)
		{
			ULS.SendTraceTag(2421718u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPSocialRestFollowingManager.Follow:UserNotFoundException:[{0}]", ex.ToString());
			throw new SociaRestUserNotFoundException(StringResourceManager.GetString(LocStringId.Social_RestException_UserNotFound));
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2233891u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFollowingManager.IsFollowed Resource Exception:[{0}]", ex2.ToString());
			throw;
		}
	}

	internal bool EnsureIsMyResource(string ExceptionText)
	{
		if (!IsMyResource)
		{
			ULS.SendTraceTag(2233920u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPSocialRestFollowingManager.EnsureIsMyResource: Resource Validation failed. Exception {0}", ExceptionText);
			throw new SociaRestResoureNotFoundException(ExceptionText);
		}
		return true;
	}
}
