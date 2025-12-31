using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Portal.ClaimProviders;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ProfilesPickerDialog : PickerDialog
{
	public ProfilesPickerDialog()
		: base(new ProfilesQueryControl(), new HierarchyResultControl(), new ProfilesEditor(), fPeoplePicker: true)
	{
		(base.QueryControl as ProfilesQueryControl).ProfileSearchFlags = (base.EditorControl as ProfilesEditor).ProfileSearchFlags;
		(base.ResultControl as HierarchyResultControl).PickerInitialData = GetInitialData();
	}

	private static SPProviderSchema GetProfileSchema(ProfileSearchFlags searchFlags)
	{
		SPProviderSchema sPProviderSchema = new SPProviderSchema();
		sPProviderSchema.SupportsHierarchy = true;
		sPProviderSchema.AddSchemaElement(new SPSchemaElement(EntityDataKeys.Picture, StringResourceManager.GetString(LocStringId.ClaimProvider_SchemaElementNames_Picture), SPSchemaElementType.DetailViewOnly));
		if ((searchFlags & ProfileSearchFlags.Organization) != 0)
		{
			sPProviderSchema.AddSchemaElement(new SPSchemaElement(EntityDataKeys.Leaders, StringResourceManager.GetString(LocStringId.ClaimProvider_SchemaElementNames_Leaders), SPSchemaElementType.Both));
			sPProviderSchema.AddSchemaElement(new SPSchemaElement(EntityDataKeys.MemberCount, StringResourceManager.GetString(LocStringId.ClaimProvider_SchemaElementNames_MemberCount), SPSchemaElementType.Both));
		}
		if ((searchFlags & ProfileSearchFlags.User) != 0)
		{
			sPProviderSchema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.Email, StringResourceManager.GetString(LocStringId.ClaimProvider_SchemaElementNames_Email), SPSchemaElementType.TableViewOnly));
			sPProviderSchema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.JobTitle, StringResourceManager.GetString(LocStringId.ClaimProvider_SchemaElementNames_JobTitle), SPSchemaElementType.Both));
			sPProviderSchema.AddSchemaElement(new SPSchemaElement(EntityDataKeys.Location, StringResourceManager.GetString(LocStringId.ClaimProvider_SchemaElementNames_Location), SPSchemaElementType.Both));
			sPProviderSchema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.SIPAddress, StringResourceManager.GetString(LocStringId.ClaimProvider_SchemaElementNames_SIPAddress), SPSchemaElementType.DetailViewOnly));
			sPProviderSchema.AddSchemaElement(new SPSchemaElement(PeopleEditorEntityDataKeys.WorkPhone, StringResourceManager.GetString(LocStringId.ClaimProvider_SchemaElementNames_WorkPhone), SPSchemaElementType.TableViewOnly));
		}
		return sPProviderSchema;
	}

	private SPProviderInitialData GetInitialData()
	{
		SPProviderInitialData sPProviderInitialData = new SPProviderInitialData();
		sPProviderInitialData.Description = SPResource.GetString("PikcerEmptyResultText");
		sPProviderInitialData.DefaultImageUrl = "Images/PICKERDEFAULT.GIF";
		sPProviderInitialData.DefaultSipUrl = "images/STSICON.GIF";
		sPProviderInitialData.PickerEnabled = true;
		Uri uri = null;
		SPWeb contextWeb = SPControl.GetContextWeb(Context);
		uri = new Uri(contextWeb.Url);
		sPProviderInitialData.ContextUrl = ((null == uri) ? string.Empty : uri.ToString());
		sPProviderInitialData.HierarchialDisplayEnabled = true;
		sPProviderInitialData.DetailedViewEnabled = true;
		sPProviderInitialData.ResultTypeIsJson = true;
		sPProviderInitialData.ContextUrl = SPControl.GetContextWeb(HttpContext.Current).Url;
		sPProviderInitialData.ResultDisplay = SPDefaultResultDisplayType.DetailedView;
		SPProviderSchema profileSchema = GetProfileSchema((base.EditorControl as ProfilesEditor).ProfileSearchFlags);
		sPProviderInitialData.InitialSchema = new SPProviderSchema[1] { profileSchema };
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		SPSchemaElement[] providerSchema = profileSchema.ProviderSchema;
		foreach (SPSchemaElement sPSchemaElement in providerSchema)
		{
			dictionary.Add(sPSchemaElement.Name, sPSchemaElement.DisplayName);
		}
		sPProviderInitialData.TableViewColumns = dictionary;
		if (base.QueryControl is ProfilesQueryControl { HierarchyProvider: not null } profilesQueryControl)
		{
			SPProviderHierarchyTree hierarchy = profilesQueryControl.HierarchyProvider.GetHierarchy(new Uri(sPProviderInitialData.ContextUrl), null, 2);
			if (hierarchy != null)
			{
				sPProviderInitialData.InitialHierarchy = new SPProviderHierarchyTree[1] { hierarchy };
			}
		}
		sPProviderInitialData.ResultTypes = new string[3]
		{
			ClaimProvider.UserClaimType,
			ClaimProvider.OrganizationClaimType,
			ClaimProvider.DistributionListClaimType
		};
		return sPProviderInitialData;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (base.CustomProperty != null)
		{
			((ProfilesEditor)base.EditorControl).ApplicationID = base.CustomProperty;
		}
	}
}
