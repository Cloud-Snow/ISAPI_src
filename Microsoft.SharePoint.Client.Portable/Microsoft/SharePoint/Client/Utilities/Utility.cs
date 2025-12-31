using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client.Utilities;

[ScriptType("SP.Utilities.Utility", ServerTypeId = "{16f43e7e-bf35-475d-b677-9dc61e549339}")]
public static class Utility
{
	[Remote]
	public static File CreateWikiPageInContextWeb(ClientRuntimeContext context, WikiPageCreationInformation parameters)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (parameters == null)
			{
				throw ClientUtility.CreateArgumentNullException("parameters");
			}
			if (parameters != null)
			{
				if (parameters.ServerRelativeUrl != null && parameters.ServerRelativeUrl.Length == 0)
				{
					throw ClientUtility.CreateArgumentException("parameters.ServerRelativeUrl");
				}
				if (parameters.ServerRelativeUrl != null && (!parameters.ServerRelativeUrl.StartsWith("/", StringComparison.Ordinal) || !Uri.TryCreate(parameters.ServerRelativeUrl, UriKind.Relative, out var _)))
				{
					throw ClientUtility.CreateArgumentException("parameters.ServerRelativeUrl");
				}
			}
		}
		return new File(context, new ObjectPathStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "CreateWikiPageInContextWeb", new object[1] { parameters }));
	}

	[Remote]
	public static ClientResult<LogAppErrorResult> LogCustomRemoteAppError(ClientRuntimeContext context, Guid productId, string error)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (productId == Guid.Empty)
			{
				throw ClientUtility.CreateArgumentException("productId");
			}
			if (error == null)
			{
				throw ClientUtility.CreateArgumentNullException("error");
			}
			if (error != null && error.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("error");
			}
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "LogCustomRemoteAppError", new object[2] { productId, error });
		context.AddQuery(clientAction);
		ClientResult<LogAppErrorResult> clientResult = new ClientResult<LogAppErrorResult>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientObjectList<ListItem> LocalizeWebPartGallery(ClientRuntimeContext context, ListItemCollection items)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ClientObjectList<ListItem>(context, new ObjectPathStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "LocalizeWebPartGallery", new object[1] { items }));
	}

	[Remote]
	public static ClientResult<AppLicenseCollection> GetAppLicenseInformation(ClientRuntimeContext context, Guid productId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "GetAppLicenseInformation", new object[1] { productId });
		context.AddQuery(clientAction);
		ClientResult<AppLicenseCollection> clientResult = new ClientResult<AppLicenseCollection>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static void ImportAppLicense(ClientRuntimeContext context, string licenseTokenToImport, string contentMarket, string billingMarket, string appName, string iconUrl, string providerName, int appSubtype)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "ImportAppLicense", new object[7] { licenseTokenToImport, contentMarket, billingMarket, appName, iconUrl, providerName, appSubtype });
		context.AddQuery(query);
	}

	[Remote]
	public static ClientResult<Guid> GetAppLicenseDeploymentId(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "GetAppLicenseDeploymentId", null);
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<LogAppErrorResult> LogCustomAppError(ClientRuntimeContext context, string error)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (error == null)
			{
				throw ClientUtility.CreateArgumentNullException("error");
			}
			if (error != null && error.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("error");
			}
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "LogCustomAppError", new object[1] { error });
		context.AddQuery(clientAction);
		ClientResult<LogAppErrorResult> clientResult = new ClientResult<LogAppErrorResult>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<string> GetLocalizedString(ClientRuntimeContext context, string source, string defaultResourceFile, int language)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "GetLocalizedString", new object[3] { source, defaultResourceFile, language });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ListItem CreateNewDiscussion(ClientRuntimeContext context, List list, string title)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ListItem(context, new ObjectPathStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "CreateNewDiscussion", new object[2] { list, title }));
	}

	[Remote]
	public static ListItem CreateNewDiscussionReply(ClientRuntimeContext context, ListItem parent)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ListItem(context, new ObjectPathStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "CreateNewDiscussionReply", new object[1] { parent }));
	}

	[Remote]
	public static void MarkDiscussionAsFeatured(ClientRuntimeContext context, string listID, string topicIDs)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "MarkDiscussionAsFeatured", new object[2] { listID, topicIDs });
		context.AddQuery(query);
	}

	[Remote]
	public static void UnmarkDiscussionAsFeatured(ClientRuntimeContext context, string listID, string topicIDs)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "UnmarkDiscussionAsFeatured", new object[2] { listID, topicIDs });
		context.AddQuery(query);
	}

	[Remote]
	public static ClientResult<bool> IsEmailServerSet(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "IsEmailServerSet", new object[1] { web });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static IList<PrincipalInfo> SearchPrincipals(ClientRuntimeContext context, Web web, string input, PrincipalType scopes, PrincipalSource sources, UserCollection usersContainer, int maxCount)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (web == null)
			{
				throw ClientUtility.CreateArgumentNullException("web");
			}
			if (input == null)
			{
				throw ClientUtility.CreateArgumentNullException("input");
			}
			if (input != null && input.Length > 255)
			{
				throw ClientUtility.CreateArgumentException("input");
			}
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "SearchPrincipals", new object[6] { web, input, scopes, sources, usersContainer, maxCount });
		context.AddQuery(clientAction);
		IList<PrincipalInfo> list = new List<PrincipalInfo>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<PrincipalInfo>(list));
		return list;
	}

	[Remote]
	public static ClientResult<string> GetCurrentUserEmailAddresses(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "GetCurrentUserEmailAddresses", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<string> CreateEmailBodyForInvitation(ClientRuntimeContext context, string pageAddress)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "CreateEmailBodyForInvitation", new object[1] { pageAddress });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<string> GetPeoplePickerURL(ClientRuntimeContext context, Web web, FieldUser fieldUser)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (web == null)
			{
				throw ClientUtility.CreateArgumentNullException("web");
			}
			if (fieldUser == null)
			{
				throw ClientUtility.CreateArgumentNullException("fieldUser");
			}
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "GetPeoplePickerURL", new object[2] { web, fieldUser });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<PrincipalInfo> ResolvePrincipal(ClientRuntimeContext context, Web web, string input, PrincipalType scopes, PrincipalSource sources, UserCollection usersContainer, bool inputIsEmailOnly)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (web == null)
			{
				throw ClientUtility.CreateArgumentNullException("web");
			}
			if (input != null && input.Length > 255)
			{
				throw ClientUtility.CreateArgumentException("input");
			}
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "ResolvePrincipal", new object[6] { web, input, scopes, sources, usersContainer, inputIsEmailOnly });
		context.AddQuery(clientAction);
		ClientResult<PrincipalInfo> clientResult = new ClientResult<PrincipalInfo>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<string> GetLowerCaseString(ClientRuntimeContext context, string sourceValue, int lcid)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "GetLowerCaseString", new object[2] { sourceValue, lcid });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static IList<string> GetUserPermissionLevels(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "GetUserPermissionLevels", null);
		context.AddQuery(clientAction);
		IList<string> list = new List<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<string>(list));
		return list;
	}

	[Remote]
	public static void SendEmail(ClientRuntimeContext context, EmailProperties properties)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "SendEmail", new object[1] { properties });
		context.AddQuery(query);
	}

	[Remote]
	public static ClientResult<string> FormatDateTime(ClientRuntimeContext context, Web web, DateTime datetime, DateTimeFormat format)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "FormatDateTime", new object[3] { web, datetime, format });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<bool> IsUserLicensedForEntityInContext(ClientRuntimeContext context, string licensableEntity)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{16f43e7e-bf35-475d-b677-9dc61e549339}", "IsUserLicensedForEntityInContext", new object[1] { licensableEntity });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
