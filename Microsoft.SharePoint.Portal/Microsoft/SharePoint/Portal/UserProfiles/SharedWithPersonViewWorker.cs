using System;
using System.Collections.Generic;
using System.Net;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[ClientCallableType(Name = "DocumentsSharedWithPerson", ServerTypeId = "{38829DE8-24F3-4034-8A05-F4BE3F29D91C}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SharedWithPersonViewWorker
{
	[ClientCallable]
	public static string GetListData(string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string person, string documentLibrary, bool onlyDocuments)
	{
		SPUser currentUser = SPContext.Current.Web.CurrentUser;
		return SharedWithViewWorker.GetSharedWithPersonData(sortFieldName, isAscendingSort, offset, rowLimit, currentUser.Name, person, documentLibrary, onlyDocuments);
	}

	[ClientCallable]
	public static string GetListDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string person, string documentLibrary, bool onlyDocuments)
	{
		SPUser currentUser = SPContext.Current.Web.CurrentUser;
		return SharedWithViewWorker.GetSharedWithPersonDataScript(webPartQualifier, sortFieldName, isAscendingSort, offset, rowLimit, currentUser.Name, person, documentLibrary, onlyDocuments);
	}

	[ClientCallableMethod(RESTfulExtensionMethod = true, OperationType = OperationType.Read, IsBeta = true)]
	internal static IEnumerable<SharedWithMeDocument> GetSharedWithPersonDocs(SPRequestUserContext context, bool isAscendingSort = false, int offset = 0, int rowLimit = 10, string sortFieldName = "LastModifiedTime")
	{
		if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU24))
		{
			using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GetSharedWithPersonDocs", TaggingUtilities.ReserveTag(8722184u), TaggingUtilities.ReserveTag(8722185u), TaggingUtilities.ReserveTag(8722186u)))
			{
				try
				{
					if (SPContext.Current == null || SPContext.Current.Web == null || SPContext.Current.Site == null)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8722187u), "GetSharedWithPersonDocs:No SPContext");
						throw new InvalidOperationException("currentSPContextNullOrInvalid");
					}
					if (SPContext.Current.Web.CurrentUser == null)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8722188u), "GetSharedWithPersonDocs:No current user");
						throw new InvalidOperationException("currentUserNull");
					}
					if (!SPContext.Current.Web.WebTemplate.Equals("SPSPERS", StringComparison.OrdinalIgnoreCase))
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8722189u), "GetSharedWithPersonDocs:Not personal site");
						throw new InvalidOperationException("currentWebTemplateNotPersonalSite");
					}
					if (SPContext.Current.Web.CurrentUser.IsSiteAdmin)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8722190u), "GetSharedWithPersonDocs:Not another user's site");
						throw new InvalidOperationException("currentUserIsSiteOwner");
					}
					if (string.IsNullOrEmpty(SPContext.Current.Site.OwnerLoginName))
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8722191u), "GetSharedWithPersonDocs:No site owner");
						throw new InvalidOperationException("currentSiteHasNoOwner");
					}
					return SharedWithViewWorker.GetSharedWithPersonResultsAsSharedWithMeDocs(SharedWithViewWorker.GetSearchSortFieldName(sortFieldName), isAscendingSort, offset, rowLimit, SPContext.Current.Web.CurrentUser.LoginName, SPContext.Current.Site.OwnerLoginName);
				}
				catch (InvalidPropertyException ex)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8722192u), ex);
					ClientServiceException ex2 = new ClientServiceException(ex.Message, ex);
					ex2.ErrorInformation = new ErrorInformation();
					ex2.ErrorInformation.HttpStatusCode = HttpStatusCode.BadRequest;
					throw ex2;
				}
				catch (SearchServiceNotFoundException ex3)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8722193u), ex3);
					throw;
				}
				catch (Exception ex4)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8722194u), ex4);
					throw;
				}
			}
		}
		throw new NotImplementedException();
	}
}
