using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Directory;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Groups;

internal static class FederatedDirectoryExtensions
{
	internal static User FindUser(this DirectorySession session, SPUser user)
	{
		if (user == null)
		{
			throw new ArgumentException(null, "user");
		}
		return session.FindUser(user.LoginName);
	}

	internal static User FindUser(this DirectorySession session, string userQuery)
	{
		if (userQuery == null)
		{
			throw new ArgumentException(null, "userQuery");
		}
		User user = null;
		Guid guid = Guid.Empty;
		try
		{
			using (new SPMonitoredScope("Calling DirectorySession.GetUserId", TraceSeverity.Medium))
			{
				guid = session.GetUserId(DirectoryObject.BuiltInSchema.Properties.PrincipalName, userQuery);
			}
			if (guid == Guid.Empty)
			{
				ULS.SendTraceTag(6169800u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Federated Directory User not found for supplied PrincipalName. PrincipalName: '{0}'", userQuery);
				return null;
			}
			using (new SPMonitoredScope("Calling DirectorySession.GetUser", TraceSeverity.Medium))
			{
				user = session.GetUser(guid, FederatedDirectoryUtilities.GetUserRequestSchema());
			}
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "Federated directory failed in DirectorySession.GetUser. User ID: '{0}'. Query string: '{1}'. Exception: '{2}'", new object[3]
			{
				guid,
				userQuery,
				ex.ToString()
			});
			if (FederatedDirectoryUtilities.ErrorHandling.ShouldExceptionCauseEvent(ex))
			{
				ULS.SendMappedEventTag(6169801u, ULSEvent.eventAuthentication_FederatedDirectoryOperationFailed, FederatedDirectoryUtilities.AppendCorrelationId(text));
			}
			else
			{
				ULS.SendTraceTag(6169802u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, text);
			}
		}
		if (user == null)
		{
			ULS.SendTraceTag(6169803u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Federated Directory User not found for supplied query. Query string: '{0}'", userQuery);
		}
		return user;
	}

	internal static Group FindGroup(this DirectorySession session, string groupQuery)
	{
		Guid result = Guid.Empty;
		if (Guid.TryParse(groupQuery, out result))
		{
			ULS.SendTraceTag(6169804u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Group query is a Guid. Attempting lookup by Group ID. Group query string: '{0}'", groupQuery);
			Group groupById = session.GetGroupById(result);
			if (groupById != null)
			{
				ULS.SendTraceTag(6169805u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Found group by ID. Group query string: '{0}'", groupQuery);
				return groupById;
			}
		}
		Guid guid = Guid.Empty;
		string[] array = new string[2]
		{
			DirectoryObject.BuiltInSchema.Properties.DisplayName,
			DirectoryObject.BuiltInSchema.Properties.Alias
		};
		string[] array2 = array;
		foreach (string text in array2)
		{
			try
			{
				using (new SPMonitoredScope("Calling DirectorySession.GetGroupId", TraceSeverity.Medium))
				{
					guid = session.GetGroupId(text, groupQuery);
				}
				if (guid == Guid.Empty)
				{
					ULS.SendTraceTag(6169806u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "No Group ID found by property lookup. Property name: '{0}'. Group query string: '{1}'", text, groupQuery);
					continue;
				}
			}
			catch (NotImplementedException)
			{
				ULS.SendTraceTag(6169807u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Lookup by property not implemented. Property name: '{0}'. Group query string: '{1}' ", text, groupQuery);
				continue;
			}
			catch (NotSupportedException)
			{
				ULS.SendTraceTag(6169808u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Lookup by property not supported. Property name: '{0}'. Group query string: '{1}' ", text, groupQuery);
				continue;
			}
			catch (Exception ex3)
			{
				string text2 = string.Format(CultureInfo.InvariantCulture, "Federated directory failed in DirectorySession.GetGroup. Property name: '{0}'. Group query string: '{1}'. Exception: {2}", new object[3]
				{
					text,
					groupQuery,
					ex3.ToString()
				});
				if (FederatedDirectoryUtilities.ErrorHandling.ShouldExceptionCauseEvent(ex3))
				{
					ULS.SendMappedEventTag(6169809u, ULSEvent.eventAuthentication_FederatedDirectoryOperationFailed, FederatedDirectoryUtilities.AppendCorrelationId(text2));
				}
				else
				{
					ULS.SendTraceTag(6169810u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, text2);
				}
				continue;
			}
			ULS.SendTraceTag(6169811u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Found a Group ID by property lookup. Property name: '{0}'. Group query string: '{1}' Group ID: '{2}'", text, groupQuery, guid);
			Group groupById2 = session.GetGroupById(guid);
			if (groupById2 == null)
			{
				ULS.SendTraceTag(6169812u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Got a Group ID by property lookup, but DirectorySession.GetGroup returned null. Property name: '{0}'. Group query string: '{1}' Group ID: '{2}'", text, groupQuery, guid);
			}
			else
			{
				ULS.SendTraceTag(6169813u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Got a Group object by property lookup. Property name: '{0}'. Group query string: '{1}' Group ID: '{2}'", text, groupQuery, guid);
			}
			return groupById2;
		}
		ULS.SendTraceTag(6169814u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "No Group found by property lookup. Group query string: '{0}'", groupQuery);
		return null;
	}

	internal static SPUnifiedGroup GetSPUnifiedGroup(this DirectorySession session, Guid groupId)
	{
		if (groupId == Guid.Empty)
		{
			ULS.SendTraceTag(6169815u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "Supplied group ID was the empty GUID.");
		}
		Group groupById = session.GetGroupById(groupId);
		if (groupById == null)
		{
			ULS.SendTraceTag(6169816u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "GetGroupById returned null. Group ID: {0}", groupId);
			return null;
		}
		ULS.SendTraceTag(6169817u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Got a Group object by ID. Group ID: {0}", groupId);
		return new SPUnifiedGroup(groupById);
	}

	internal static List<SPUnifiedGroup> FindSPUnifiedGroups(this DirectorySession session, string groupQuery, SPReliabilityMonitor monitor = null)
	{
		if (string.IsNullOrEmpty(groupQuery))
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "StringNullOrEmptyMessage", "groupQuery"), "groupQuery");
		}
		List<KeyValuePair<string, object>> list = new List<KeyValuePair<string, object>>();
		list.Add(new KeyValuePair<string, object>(DirectoryObject.BuiltInSchema.Properties.DisplayName, groupQuery));
		list.Add(new KeyValuePair<string, object>(DirectoryObject.BuiltInSchema.Properties.Alias, groupQuery));
		List<KeyValuePair<string, object>> properties = list;
		IEnumerable<Group> enumerable = null;
		try
		{
			using (new SPMonitoredScope("Calling DirectorySession.GetGroups", TraceSeverity.Medium))
			{
				enumerable = session.GetGroups(properties, MatchOption.Prefix, FederatedDirectoryUtilities.GetGroupRequestSchema());
			}
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "FindSPUnifiedGroups_v2: Federated directory failed in DirectorySession.GetGroups. Group query string: '{0}' Exception: '{1}'.", new object[2]
			{
				groupQuery,
				ex.ToString()
			});
			if (FederatedDirectoryUtilities.ErrorHandling.ShouldExceptionCauseEvent(ex))
			{
				ULS.SendMappedEventTag(6333148u, ULSEvent.eventAuthentication_FederatedDirectoryOperationFailed, FederatedDirectoryUtilities.AppendCorrelationId(text));
				monitor?.UnexpectedFailure(TaggingUtilities.ReserveTag(6672642u), ex);
			}
			else
			{
				ULS.SendTraceTag(6333149u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, text);
				monitor?.ExpectedFailure(TaggingUtilities.ReserveTag(6672643u), ex);
			}
		}
		List<SPUnifiedGroup> list2 = new List<SPUnifiedGroup>();
		if (enumerable == null)
		{
			ULS.SendTraceTag(6333150u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, "FindSPUnifiedGroups_v2: GetGroups returned null. Group query string: '{0}'.", groupQuery);
		}
		else
		{
			foreach (Group item in enumerable)
			{
				SPUnifiedGroup sPUnifiedGroup = new SPUnifiedGroup(item);
				list2.Add(sPUnifiedGroup);
				ULS.SendTraceTag(6333151u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "FindSPUnifiedGroups_v2: Found a group. ID: '{0}' Display name: '{1}' Group query string: '{2}'.", sPUnifiedGroup.Id.ToString(), sPUnifiedGroup.DisplayName, groupQuery);
			}
		}
		ULS.SendTraceTag(6333152u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "FindSPUnifiedGroups_v2: GetGroups returned groups. Group query string: '{0}' Groups found: '{1}'.", groupQuery, list2.Count);
		return list2;
	}

	private static Group GetGroupById(this DirectorySession session, Guid groupId)
	{
		Group obj = null;
		try
		{
			using (new SPMonitoredScope("Calling DirectorySession.GetGroup", TraceSeverity.Medium))
			{
				obj = session.GetGroup(groupId, FederatedDirectoryUtilities.GetGroupRequestSchema());
			}
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "Federated directory failed in DirectorySession.GetGroup. GroupId: '{0}'. Exception: '{1}'", new object[2]
			{
				groupId,
				ex.ToString()
			});
			if (FederatedDirectoryUtilities.ErrorHandling.ShouldExceptionCauseEvent(ex))
			{
				ULS.SendMappedEventTag(6169827u, ULSEvent.eventAuthentication_FederatedDirectoryOperationFailed, FederatedDirectoryUtilities.AppendCorrelationId(text));
			}
			else
			{
				ULS.SendTraceTag(6169856u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Monitorable, text);
			}
		}
		if (obj == null)
		{
			ULS.SendTraceTag(6169857u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "DirectorySession.GetGroup returned null. Group ID: '{0}'.", groupId);
		}
		else
		{
			ULS.SendTraceTag(6169858u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Got a Group object by ID. Group ID: '{0}'", groupId);
		}
		return obj;
	}

	private static SPClaimProvider GetFederatedDirectoryClaimProvider()
	{
		SPClaimProviderDefinition claimProvider = SPClaimProviderManager.Local.GetClaimProvider(FederatedDirectoryClaimProvider.InternalName);
		return claimProvider.ClaimProvider;
	}
}
