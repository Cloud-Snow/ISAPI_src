using System;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Portal.Infrastructure;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ProfileRedirect : SiteAdminPage
{
	public const string ApplicationParameterName = "Application";

	public const string EntityParameterName = "EntityName";

	public const string EntityNamespaceParameterName = "EntityNamespace";

	public const string ItemIdParameterName = "ItemId";

	public const string PersonParameterName = "Person";

	public const string DiscussionParameterName = "Discussion";

	protected PageLevelError PageLevelError;

	private IMetadataCatalog metadataCatalog;

	private IMetadataCatalog MetadataCatalog
	{
		get
		{
			if (metadataCatalog == null)
			{
				metadataCatalog = BdcUtility.GetMetadataCatalog();
			}
			return metadataCatalog;
		}
	}

	protected void Page_Load(object sender, EventArgs e)
	{
		try
		{
			string value = SPRequestParameterUtility.GetValue<string>(base.Request, "EntityNamespace");
			if (value != null)
			{
				string value2 = SPRequestParameterUtility.GetValue<string>(base.Request, "EntityName");
				try
				{
					IEntity entity = null;
					try
					{
						entity = BdcUtility.GetEntity(MetadataCatalog, value, value2);
					}
					catch (MetadataObjectNotFoundException ex)
					{
						ULS.SendTraceTag(959543418u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "ProfileRedirect: Attempt to redirect to profile page for a non-existent entity. Error was: " + ex.ToString());
						string stringErrorMessage = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BusinessDataProfiles_NoEntity_Error), new object[2] { entity.Namespace, entity.Name });
						ErrorUtils.RedirectToStandardErrorPage(stringErrorMessage);
						return;
					}
					if (!entity.ContainsDefaultAction())
					{
						string stringErrorMessage2 = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BusinessDataProfiles_NoDefaultAction_Error), new object[2] { entity.Namespace, entity.Name });
						ErrorUtils.RedirectToStandardErrorPage(stringErrorMessage2);
						return;
					}
					try
					{
						IAction defaultAction = entity.GetDefaultAction();
						string value3 = SPRequestParameterUtility.GetValue<string>(base.Request, "ItemId");
						object[] array = null;
						IEntityInstance instance;
						if (EntityInstanceIdEncoder.IsEncodedIdentifier(value3))
						{
							array = EntityInstanceIdEncoder.DecodeEntityInstanceId(value3);
							instance = entity.FindSpecific(new Identity(array), entity.GetLobSystem().GetLobSystemInstances()[0].Value, readNow: false);
						}
						else
						{
							EntityInstanceReference entityInstanceReference = EntityInstanceReference.Deserialize(value3, MetadataCatalog);
							instance = entityInstanceReference.Materialize(readNow: false);
						}
						string parameterizedUrl = defaultAction.GetParameterizedUrl(instance);
						parameterizedUrl = BdcUtility.GetMappedUrl(parameterizedUrl);
						parameterizedUrl = SPUtility.GetServerRelativeUrlFromPrefixedUrl(parameterizedUrl);
						SPUtility.Redirect(parameterizedUrl, SPRedirectFlags.Trusted | SPRedirectFlags.DoNotEncodeUrl, Context);
						return;
					}
					catch (MetadataObjectNotFoundException ex2)
					{
						ULS.SendTraceTag(959543600u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "ProfileRedirect: Attempt to access a nonexistent action. Error was: " + ex2.ToString());
						string stringErrorMessage3 = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BusinessDataProfiles_NoAction_Error), new object[2] { entity.Namespace, entity.Name });
						ErrorUtils.RedirectToStandardErrorPage(stringErrorMessage3);
						return;
					}
				}
				catch (MetadataException ex3)
				{
					ULS.SendTraceTag(959543601u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "ProfileRedirect: Metadataexception while redirecting to the profile page. " + ex3.ToString());
					ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.BdcClients_MetaData_Error));
					return;
				}
			}
			PageLevelError.ErrorTextLocId = LocStringId.BusinessDataProfiles_NoProfileType_Error;
		}
		catch (ThreadAbortException)
		{
			throw;
		}
		catch (Exception ex5)
		{
			ULS.SendTraceTag(929593700u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "ProfileRedirect: Unknown exception occurred on the profile redirector page. " + ex5.ToString());
			ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.BdcClients_Unknown_Error));
		}
	}
}
