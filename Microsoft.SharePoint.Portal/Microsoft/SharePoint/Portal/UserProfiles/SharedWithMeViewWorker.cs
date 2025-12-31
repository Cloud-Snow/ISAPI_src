using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[ClientCallableType(Name = "DocumentsSharedWithMe", ServerTypeId = "{1118EF92-5F52-4DE7-853F-EDF3F1229990}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SharedWithMeViewWorker
{
	[ClientCallable]
	public static string GetListDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit, bool includeCacheData, bool includeRSIData, int searchOffset)
	{
		return GetListDataScript(webPartQualifier, sortFieldName, isAscendingSort, offset, rowLimit);
	}

	[ClientCallable]
	public static string GetListDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit)
	{
		SPUser currentUser = SPContext.Current.Web.CurrentUser;
		return SharedWithViewWorker.GetListDataScript(webPartQualifier, sortFieldName, isAscendingSort, offset, rowLimit, currentUser.LoginName, isHighlightsView: false, excludeFolders: false, excludeDocuments: false);
	}

	[ClientCallable]
	public static string GetListData(string sortFieldName, bool isAscendingSort, int offset, int rowLimit)
	{
		SPUser currentUser = SPContext.Current.Web.CurrentUser;
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU22))
		{
			return SharedWithViewWorker.GetListData(sortFieldName, isAscendingSort, offset, rowLimit, currentUser.LoginName);
		}
		return SharedWithViewWorker.GetListData(sortFieldName, isAscendingSort, offset, rowLimit, currentUser.Name);
	}

	[ClientCallable]
	internal static string GetFoldersSharedWithMeListDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit, bool renderEmptyList)
	{
		SPUser currentUser = SPContext.Current.Web.CurrentUser;
		return SharedWithViewWorker.GetListDataScript(webPartQualifier, sortFieldName, isAscendingSort, offset, rowLimit, currentUser.LoginName, isHighlightsView: false, excludeFolders: false, excludeDocuments: true);
	}

	[ClientCallableMethod(RESTfulExtensionMethod = true, OperationType = OperationType.Read)]
	internal static IEnumerable<SharedWithMeDocument> GetSharedWithMeDocs(SPRequestUserContext context, int offset, int rowLimit = 10, string sortFieldName = "LastModifiedTime", bool isAscending = false)
	{
		try
		{
			return SharedWithViewWorker.GetSharedWithResultsAsSharedWithMeDocs(SharedWithViewWorker.GetSearchSortFieldName(sortFieldName), VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU24) && isAscending, offset, rowLimit).ToList();
		}
		catch (InvalidPropertyException ex)
		{
			ClientServiceException ex2 = new ClientServiceException(ex.Message, ex);
			ex2.ErrorInformation = new ErrorInformation();
			ex2.ErrorInformation.HttpStatusCode = HttpStatusCode.BadRequest;
			throw ex2;
		}
	}
}
