using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialRestFeedManager", ServerTypeId = "0756D6A9-6830-4161-991D-E3CEC6C94E22", ObjectUrlPathPropertyName = "Microsoft.Office.Server.Social.SocialRestResourceUrlPath.GetUrlPath")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPSocialRestFeedManager
{
	public SPSocialFeedManager SocialFeedManager { get; set; }

	[ClientCallable]
	public SPSocialRestFeedManager()
	{
		try
		{
			using Microsoft.Office.Server.Social.RESTMonitor rESTMonitor = new Microsoft.Office.Server.Social.RESTMonitor("SPSocialRestFeedManager", Microsoft.Office.Server.Social.RESTMonitorType.RootResource);
			if (!rESTMonitor.IsAuthenticated)
			{
				throw new SocialRestUnauthorizedException();
			}
			SocialFeedManager = new SPSocialFeedManager();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114944u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeedManager.CTOR Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	public SPSocialRestFeedManager(SPSocialFeedManager socialFeedManager)
	{
		try
		{
			using Microsoft.Office.Server.Social.RESTMonitor rESTMonitor = new Microsoft.Office.Server.Social.RESTMonitor("SPSocialRestFeedManager", Microsoft.Office.Server.Social.RESTMonitorType.RootResource);
			if (!rESTMonitor.IsAuthenticated)
			{
				throw new SocialRestUnauthorizedException();
			}
			SocialFeedManager = socialFeedManager;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114945u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeedManager.CTOR2 Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "My", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestActor My()
	{
		try
		{
			using (new Microsoft.Office.Server.Social.RESTMonitor("My Resource", Microsoft.Office.Server.Social.RESTMonitorType.RelativeResource))
			{
				SPSocialRestActor sPSocialRestActor = new SPSocialRestActor(this);
				sPSocialRestActor.IsMyResource = true;
				return sPSocialRestActor;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114946u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeedManager.My Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "Actor", OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestActor Actor([ClientCallableParameter(Name = "item", RESTfulParameterSource = RESTfulParameterSource.Path)] string item)
	{
		try
		{
			bool flag = false;
			using Microsoft.Office.Server.Social.RESTMonitor rESTMonitor = new Microsoft.Office.Server.Social.RESTMonitor("Actor Resource", Microsoft.Office.Server.Social.RESTMonitorType.RelativeResource);
			if (string.IsNullOrEmpty(item))
			{
				throw new SocialRestInvalidClientQueryException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_MissingArgument, "item"));
			}
			string[] array = item.Split('/');
			string text;
			if (!item.StartsWith("http://", StringComparison.OrdinalIgnoreCase) && !item.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
			{
				text = ((array.Length != 2) ? item : (array[0] + "\\" + array[1]));
			}
			else
			{
				flag = true;
				text = item;
			}
			SPSocialRestActor sPSocialRestActor = new SPSocialRestActor(this, text, flag);
			bool flag2 = false;
			Microsoft.Office.Server.Social.RESTMonitorType monitorType = Microsoft.Office.Server.Social.RESTMonitorType.ChildResource;
			if (flag2 = rESTMonitor.IsPassthruResource("Actor"))
			{
				monitorType = Microsoft.Office.Server.Social.RESTMonitorType.RelativeResource;
			}
			using (new Microsoft.Office.Server.Social.RESTMonitor("Actor Resource Relationship", monitorType))
			{
				if (!flag2)
				{
					try
					{
						if (!flag)
						{
							SPMicrofeedManager sPMicrofeedManager = new SPMicrofeedManager();
							MicroBlogEntity mbEntity = sPMicrofeedManager.CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(text, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
							sPSocialRestActor.FollowableItemActor = new SPSocialActor(mbEntity);
						}
					}
					catch
					{
						ULS.SendTraceTag(2470730u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPSocialRestFeedManager.Actor Resource could not be groked");
					}
				}
				return sPSocialRestActor;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2114947u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestFeedManager.Actor Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}

	[ClientCallableMethod(Name = "Post", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	public SPSocialRestThread Post([ClientCallableParameter(Name = "ID")] string ID)
	{
		try
		{
			SPSocialRestThread sPSocialRestThread = null;
			using Microsoft.Office.Server.Social.RESTMonitor rESTMonitor = new Microsoft.Office.Server.Social.RESTMonitor("Post Resource", Microsoft.Office.Server.Social.RESTMonitorType.RootResource);
			SocialFeedManager = new SPSocialFeedManager();
			SPSocialRestActor socialRestActor = new SPSocialRestActor(this);
			sPSocialRestThread = new SPSocialRestThread(socialRestActor);
			if (!rESTMonitor.IsPassthruResource("Post"))
			{
				if (ID == null)
				{
					throw new SocialRestServerObjectNullReferenceException(Microsoft.Office.Server.Social.SPSocialUtil.FormatMessage(LocStringId.Social_RestException_MissingArgument, "ID"));
				}
				sPSocialRestThread.SocialThread = SocialFeedManager.GetFullThread(ID);
			}
			return sPSocialRestThread;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2200337u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialRestThread.Post Resource Exception:[{0}]", ex.ToString());
			throw;
		}
	}
}
