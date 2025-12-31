using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Threading;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.BusinessData.Administration;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Portal.Infrastructure;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

internal static class CreateProfileDialogHelper
{
	private class CreateProfilePageOperation
	{
		private const string KeyPrefix = "ProfilePageOperation-";

		private const char Separator = '#';

		private const int SecondsUntilPurge = 3600;

		private DateTime creationTime;

		private string resultsHtml;

		internal string ResultsHtml => resultsHtml;

		internal CreateProfilePageOperation(string resultsHtml)
		{
			creationTime = DateTime.UtcNow;
			this.resultsHtml = resultsHtml;
		}

		private CreateProfilePageOperation()
		{
		}

		internal static Guid AddOperation(CreateProfilePageOperation operation)
		{
			Guid result = Guid.Empty;
			if (SPContext.Current != null)
			{
				SPPropertyBag properties = SPContext.Current.Web.Properties;
				result = Guid.NewGuid();
				string key = "ProfilePageOperation-" + result.ToString();
				properties.Add(key, operation.Serialize());
				properties.Update();
			}
			return result;
		}

		internal static CreateProfilePageOperation GetAndRemoveOperation(Guid id)
		{
			CreateProfilePageOperation createProfilePageOperation = null;
			if (SPContext.Current != null)
			{
				SPWeb web = SPContext.Current.Web;
				SPPropertyBag properties = web.Properties;
				string key = "ProfilePageOperation-" + id.ToString();
				if (properties.ContainsKey(key))
				{
					string serializedOperation = properties[key];
					properties.Remove(key);
					bool allowUnsafeUpdates = web.AllowUnsafeUpdates;
					try
					{
						web.AllowUnsafeUpdates = true;
						properties.Update();
					}
					finally
					{
						web.AllowUnsafeUpdates = allowUnsafeUpdates;
					}
					createProfilePageOperation = new CreateProfilePageOperation();
					createProfilePageOperation.Deserialize(serializedOperation);
				}
			}
			return createProfilePageOperation;
		}

		internal static void PurgeOldOperations()
		{
			if (SPContext.Current == null)
			{
				return;
			}
			SPPropertyBag properties = SPContext.Current.Web.Properties;
			IList<string> list = new List<string>();
			foreach (string key in properties.Keys)
			{
				if (key.StartsWith("ProfilePageOperation-", StringComparison.OrdinalIgnoreCase))
				{
					bool flag = true;
					CreateProfilePageOperation createProfilePageOperation = new CreateProfilePageOperation();
					if (createProfilePageOperation.Deserialize(properties[key]) && (DateTime.UtcNow - createProfilePageOperation.creationTime).TotalSeconds < 3600.0)
					{
						flag = false;
					}
					if (flag)
					{
						list.Add(key);
					}
				}
			}
			if (list.Count <= 0)
			{
				return;
			}
			foreach (string item in list)
			{
				properties.Remove(item);
			}
			properties.Update();
		}

		private bool Deserialize(string serializedOperation)
		{
			bool result = false;
			if (!string.IsNullOrEmpty(serializedOperation))
			{
				int num = serializedOperation.IndexOf('#');
				if (num > 0)
				{
					string s = serializedOperation.Substring(0, num);
					resultsHtml = serializedOperation.Substring(checked(num + 1));
					if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out creationTime))
					{
						result = true;
					}
				}
			}
			return result;
		}

		private string Serialize()
		{
			return creationTime.ToString(CultureInfo.InvariantCulture) + '#' + resultsHtml;
		}
	}

	private class ProvisionResult
	{
		private string entityDisplayName;

		private string message;

		public string EntityDisplayName => entityDisplayName;

		public string Message => message;

		public ProvisionResult(string entityDisplayName, string message)
		{
			this.entityDisplayName = entityDisplayName;
			this.message = message;
		}
	}

	private const string EntityNameQueryFormat = "EntityName";

	private const string EntityNameSpaceQueryFormat = "EntityNS";

	private const string ResultsQuery = "Results";

	private const string RedirectorPagePath = "/_admin/BDC/CreateProfileRedirector.aspx";

	private const string ButtonOnClickScriptFormat = "location.href='{0}';//";

	internal static void GetAdminMetadataCatalog(string serviceAppId, ref BdcServiceApplicationProxy bdcServiceApplicationProxy, ref AdministrationMetadataCatalog adminMetadataCatalog)
	{
		if (!string.IsNullOrEmpty(serviceAppId))
		{
			bdcServiceApplicationProxy = ProfilePagesBdcAccessor.GetBdcServiceApplicationProxy(serviceAppId);
			adminMetadataCatalog = bdcServiceApplicationProxy.GetAdministrationMetadataCatalog();
		}
		else
		{
			bdcServiceApplicationProxy = ProfilePagesBdcAccessor.GetDefaultBdcServiceApplicationProxy(SPServiceContext.Current);
			adminMetadataCatalog = ProfilePagesBdcAccessor.GetDefaultAdministrationMetadataCatalog(SPServiceContext.Current);
		}
	}

	internal static void CheckAccessToEntities(IList<string> entityNameSpaceList, IList<string> entityNameList, string serviceAppId)
	{
		BdcServiceApplicationProxy bdcServiceApplicationProxy = null;
		AdministrationMetadataCatalog adminMetadataCatalog = null;
		GetAdminMetadataCatalog(serviceAppId, ref bdcServiceApplicationProxy, ref adminMetadataCatalog);
		if (bdcServiceApplicationProxy == null)
		{
			ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.BDC_CouldNotFindAppServiceProxy));
			return;
		}
		if (adminMetadataCatalog == null)
		{
			ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.BDC_CouldNotFindAdminCatalog));
			return;
		}
		for (int i = 0; i < entityNameList.Count; i = checked(i + 1))
		{
			ProfilePagesBdcAccessor profilePagesBdcAccessor = new ProfilePagesBdcAccessor(entityNameSpaceList[i], entityNameList[i], adminMetadataCatalog);
			if (!profilePagesBdcAccessor.HasWriteAccessToEntity())
			{
				SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
			}
		}
	}

	internal static void HandlePageSubmit(Page page, IList<string> entityNameList, IList<string> entityNameSpaceList, string serviceAppId)
	{
		if (!SPUtility.ValidateFormDigest())
		{
			return;
		}
		checked
		{
			using SPLongOperation sPLongOperation = new SPLongOperation(page);
			sPLongOperation.Begin();
			BdcServiceApplicationProxy bdcServiceApplicationProxy = null;
			AdministrationMetadataCatalog adminMetadataCatalog = null;
			GetAdminMetadataCatalog(serviceAppId, ref bdcServiceApplicationProxy, ref adminMetadataCatalog);
			if (bdcServiceApplicationProxy == null)
			{
				ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.BDC_CouldNotFindAppServiceProxy));
				return;
			}
			if (adminMetadataCatalog == null)
			{
				ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.BDC_CouldNotFindAdminCatalog));
				return;
			}
			StringBuilder stringBuilder = new StringBuilder();
			IList<ProvisionResult> list = new List<ProvisionResult>();
			int num = 0;
			for (int i = 0; i < entityNameList.Count; i++)
			{
				string text = entityNameList[i];
				string text2 = entityNameSpaceList[i];
				string text3 = string.Format(Thread.CurrentThread.CurrentUICulture, StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionDefaultEntityDisplayFormat), new object[2] { text2, text });
				string message;
				try
				{
					ProfileProvisioner profileProvisioner = new ProfileProvisioner(bdcServiceApplicationProxy, adminMetadataCatalog);
					profileProvisioner.CreateProfilePage(text2, text);
					ProfilePagesBdcAccessor profilePagesBdcAccessor = new ProfilePagesBdcAccessor(text2, text, adminMetadataCatalog);
					Microsoft.SharePoint.BusinessData.Administration.Action defaultAction = profilePagesBdcAccessor.DefaultAction;
					Uri uri = new Uri(defaultAction.Url, UriKind.Absolute);
					if (profilePagesBdcAccessor.Entity != null)
					{
						Entity entity = profilePagesBdcAccessor.Entity;
						text3 = ((!entity.ContainsLocalizedDisplayName()) ? entity.DefaultDisplayName : entity.LocalizedDisplayName);
					}
					text3 = SPHttpUtility.HtmlEncode(text3);
					message = string.Format(Thread.CurrentThread.CurrentUICulture, StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionSuccessResult), new object[1] { uri.GetLeftPart(UriPartial.Path) });
				}
				catch (ProfileProvisionException ex)
				{
					message = ex.Message;
					num++;
				}
				list.Add(new ProvisionResult(text3, message));
			}
			stringBuilder.Append("<strong>");
			if (num == 0)
			{
				stringBuilder.Append(StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionResultSummarySuccess));
			}
			else
			{
				stringBuilder.Append(StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionResultSummaryFailure));
			}
			stringBuilder.Append("</strong>");
			int num2 = 1;
			foreach (ProvisionResult item in list)
			{
				stringBuilder.Append("<p>");
				stringBuilder.Append(string.Format(Thread.CurrentThread.CurrentUICulture, StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionResultFormat), new object[3] { num2, item.EntityDisplayName, item.Message }));
				stringBuilder.Append("</p>");
				num2++;
			}
			CreateProfilePageOperation.PurgeOldOperations();
			CreateProfilePageOperation operation = new CreateProfilePageOperation(stringBuilder.ToString());
			Guid guid = CreateProfilePageOperation.AddOperation(operation);
			StringBuilder stringBuilder2 = new StringBuilder();
			stringBuilder2.Append(page.Request.RawUrl);
			stringBuilder2.Append('&');
			stringBuilder2.Append("Results");
			stringBuilder2.Append('=');
			stringBuilder2.Append(guid);
			sPLongOperation.End(stringBuilder2.ToString());
		}
	}

	internal static void InitializePage(Page page, IList<string> entityNameList, IList<string> entityNameSpaceList, MultiView multiView, System.Web.UI.WebControls.View viewResults, Button okButton, Button cancelButton, string appServiceId)
	{
		SetButtonCloseDialogScript(page, cancelButton, isCancel: true);
		Guid? value = SPRequestParameterUtility.GetValue<Guid?>(page.Request, "Results");
		if (value.HasValue)
		{
			CreateProfilePageOperation andRemoveOperation = CreateProfilePageOperation.GetAndRemoveOperation(value.Value);
			if (andRemoveOperation != null)
			{
				multiView.ActiveViewIndex = 1;
				SetButtonCloseDialogScript(page, okButton, isCancel: false);
				cancelButton.Visible = false;
				Label label = new Label();
				label.Text = andRemoveOperation.ResultsHtml;
				viewResults.Controls.Add(label);
			}
			else
			{
				ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.BDC_CouldNotFindProfileProvisionOperation));
			}
			return;
		}
		for (int i = 0; i < 2147483646; i = checked(i + 1))
		{
			string text = i.ToString(CultureInfo.InvariantCulture);
			string name = "EntityName" + text;
			string name2 = "EntityNS" + text;
			string value2 = SPRequestParameterUtility.GetValue<string>(page.Request, name);
			string value3 = SPRequestParameterUtility.GetValue<string>(page.Request, name2);
			if (string.IsNullOrEmpty(value2) && string.IsNullOrEmpty(value3))
			{
				break;
			}
			entityNameList.Add(value2);
			entityNameSpaceList.Add(value3);
		}
		if (!page.IsPostBack)
		{
			CheckAccessToEntities(entityNameSpaceList, entityNameList, appServiceId);
			CheckAccessToCurrentSite();
		}
	}

	private static void CheckAccessToCurrentSite()
	{
		SPWeb web = SPContext.Current.Web;
		if (!web.DoesUserHavePermissions(SPBasePermissions.Open | SPBasePermissions.AddAndCustomizePages))
		{
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
	}

	private static void SetButtonCloseDialogScript(Page page, Button button, bool isCancel)
	{
		Guid? value = SPRequestParameterUtility.GetValue<Guid?>(page.Request, "ReturnSiteID");
		if (value.HasValue)
		{
			using SPSite sPSite = new SPSite(value.Value);
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(sPSite.Url);
			stringBuilder.Append("/_admin/BDC/CreateProfileRedirector.aspx");
			stringBuilder.Append('?');
			stringBuilder.Append("CloseDialog");
			stringBuilder.Append("=");
			stringBuilder.Append(isCancel);
			string onClientClick = string.Format(Thread.CurrentThread.CurrentUICulture, "location.href='{0}';//", new object[1] { SPEncode.ScriptEncode(stringBuilder.ToString()) });
			button.OnClientClick = onClientClick;
		}
		else if (isCancel)
		{
			button.OnClientClick = "commonModalDialogClose(0, null);";
		}
		else
		{
			button.OnClientClick = "commonModalDialogClose(1, null);";
		}
		button.UseSubmitBehavior = false;
	}
}
