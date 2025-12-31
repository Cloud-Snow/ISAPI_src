using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Groups;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[ClientCallableType(Name = "DocumentsSharedWithGroup", ServerTypeId = "{FD1C076C-AD38-4EDE-BA3E-C1604793F5E6}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SharedWithGroupViewWorker
{
	[ClientCallable]
	public static string GetListDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit, Guid groupId, bool includeCacheData, bool includeRSIData)
	{
		return GetListDataScript(webPartQualifier, sortFieldName, isAscendingSort, offset, rowLimit, groupId);
	}

	[ClientCallable]
	public static string GetListDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit, Guid groupId)
	{
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SharedWithGroupViewWorker.GetListDataScript", TaggingUtilities.ReserveTag(7915469u), TaggingUtilities.ReserveTag(7886942u), TaggingUtilities.ReserveTag(7886943u)))
		{
			try
			{
				string groupLinkLoginName = SPUnifiedGroup.GetGroupLinkLoginName(UserToGroupLinkType.Member, groupId);
				if (!string.IsNullOrEmpty(groupLinkLoginName))
				{
					return SharedWithViewWorker.GetGroupsSharedWithUsListDataScript(webPartQualifier, sortFieldName, isAscendingSort, offset, rowLimit, groupLinkLoginName, excludeFolders: false, excludeDocuments: false, sPReliabilityMonitor);
				}
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7886944u), "SharedWithGroupViewWorker.GetListDataScript: ListDataScript result null or empty");
			}
			catch (UserProfileApplicationNotAvailableException ex)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8704129u), ex);
			}
			catch (Exception ex2)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7886945u), ex2);
			}
		}
		return null;
	}

	[ClientCallable]
	public static string GetListHighlightsDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit)
	{
		return null;
	}

	[ClientCallable]
	public static string GetListHighlightsData(int offset, int rowLimit)
	{
		return null;
	}
}
