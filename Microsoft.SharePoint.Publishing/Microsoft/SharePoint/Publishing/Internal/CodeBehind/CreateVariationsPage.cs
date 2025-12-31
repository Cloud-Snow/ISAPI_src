using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Data;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CreateVariationsPage : BasePublishingPage
{
	private delegate void setLabelInformation(DataTable dt);

	private delegate void performLabelAction(ReadOnlyCollection<VariationLabel> labels);

	internal const string VariationsSourcePageQueryStringParameter = "VariationsPageBase";

	private const string VariationsSourceUrlParameter = "Source";

	private const string VariationsModeQueryStringParameter = "mode";

	private const string ListModeArgument = "list";

	private const string WebModeArgument = "web";

	private const string ColumnLabelName = "LabelName";

	private const string ColumnDisplayName = "DisplayName";

	private const string ColumnTargetUrlName = "TargetUrl";

	private const string ColumnLabelIdName = "LabelId";

	private const string ColumnStatusName = "Status";

	private const string ColumnListSettingsUrlName = "ListSettingsUrl";

	protected Literal pageTitleinTitlePage;

	protected Label pageDescription;

	protected PageError pageError;

	protected SPGridView labelsGridView;

	protected SPGridView createdLabelsGridView;

	protected HyperLink targetLink;

	protected Label targetLabel;

	protected InputFormSection selectLabelsSection;

	protected InputFormSection createdLabelsSection;

	protected Button buttonCreateVariations;

	protected Button buttonCancel;

	private string sourceId;

	private setLabelInformation setLabelInformationDelegate;

	private performLabelAction performLabelActionDelegate;

	private CachedVariationSettings cvs;

	protected override SPBasePermissions RightsRequired
	{
		get
		{
			SPBasePermissions result = SPBasePermissions.AddListItems;
			string text = base.Request.QueryString["mode"];
			if (!string.IsNullOrEmpty(text))
			{
				if (string.CompareOrdinal(text, "list") == 0)
				{
					result = SPBasePermissions.ManageLists;
				}
				else if (string.CompareOrdinal(text, "web") == 0)
				{
					result = SPBasePermissions.ManageWeb;
				}
			}
			return result;
		}
	}

	private void SetPageLabelInformation(DataTable labelsTable)
	{
		bool flag = false;
		ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(sourceId);
		if (!base.CurrentPublishingWeb.IsInVariationSourceHierarchy)
		{
			pageError.EncodedErrorText = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewVariationsPageNotInSourceHierarchyError"));
			return;
		}
		if (cvs.UserConfiguredEnableAutoSpawn && objectSerializer.ListItem.Level == SPFileLevel.Published)
		{
			pageTitleinTitlePage.Text = Resources.GetString("VariationsErrorPageConfiguredWithEnableAutoSpawnTitle");
			pageDescription.Text = Resources.GetString("VariationsErrorPageConfiguredWithEnableAutoSpawnDescription");
			return;
		}
		PublishingPage publishingPage = new PublishingPage(objectSerializer.ListItem);
		PublishingWeb publishingWeb = null;
		PublishingPage publishingPage2 = null;
		foreach (VariationLabel spawnedLabel in cvs.SpawnedLabels)
		{
			if (spawnedLabel.IsSource)
			{
				continue;
			}
			try
			{
				publishingWeb = publishingPage.PublishingWeb.GetVariation(spawnedLabel);
				if (publishingWeb != null)
				{
					flag = true;
					publishingPage2 = publishingPage.GetVariation(spawnedLabel);
					if (publishingPage2 == null)
					{
						AddLabelToTable(labelsTable, spawnedLabel, publishingWeb.Url);
					}
				}
			}
			finally
			{
				if (publishingWeb != null)
				{
					publishingWeb.Close();
					publishingWeb = null;
				}
				if (publishingPage2 != null)
				{
					publishingPage2.ListItem.Web.Close();
					publishingPage2 = null;
				}
			}
		}
		if (labelsTable.Rows.Count == 0)
		{
			if (!flag)
			{
				pageTitleinTitlePage.Text = Resources.GetString("CreateVariationNoLabelsTitle");
				pageDescription.Text = Resources.GetString("CreateNewVariationsPageNoParentPeerErrorDescription");
			}
			else
			{
				pageTitleinTitlePage.Text = Resources.GetString("CreateNewVariationsPageNoUnspawnedVariationsErrorTitle");
				pageDescription.Text = Resources.GetString("CreateNewVariationsPageNoUnspawnedVariationsErrorDescription");
			}
		}
	}

	private void PerformPageLabelAction(ReadOnlyCollection<VariationLabel> labels)
	{
		ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(sourceId);
		PublishingPage publishingPage = new PublishingPage(objectSerializer.ListItem);
		string text = CommonUtilities.ConcatUrls(base.CurrentPublishingWeb.Url, publishingPage.Url);
		VariationWorkItemHelper.EnqueueCreatePageJobs(text, publishingPage.ListItem.ID, labels);
		string secondPart = string.Format(CultureInfo.InvariantCulture, SubmitVariationsPage.submitVariationsPageUrl, new object[3]
		{
			SPHttpUtility.UrlKeyValueEncode(objectSerializer.File.ServerRelativeUrl),
			SPHttpUtility.UrlKeyValueEncode(SubmitVariationsPage.submitVariationTypeCreatePage),
			SPHttpUtility.UrlKeyValueEncode(text)
		});
		secondPart = CommonUtilities.ConcatUrls(SPUtility.GetWebLayoutsFolder(base.Web), secondPart);
		SPUtility.Redirect(secondPart, SPRedirectFlags.Default, Context);
	}

	private void SetListLabelInformation(DataTable labelsTable)
	{
		ObjectSerializer listObj = ObjectSerializer.GetObjectSerializer(sourceId);
		if (listObj == null || listObj.Type != "SPList" || listObj.List == null)
		{
			ULS.SendTraceTag(803159u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CreateVariation.aspx: can't find list indicated by query string parameter");
			return;
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(listObj.Site.ID);
			using SPWeb web = sPSite.OpenWeb(listObj.Web.ID);
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
			if (publishingWeb == null || !publishingWeb.IsInVariationSourceHierarchy)
			{
				pageError.EncodedErrorText = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewVariationsListNotInSourceHierarchyError"));
			}
			else
			{
				SPList list = listObj.List;
				if (!MultiLingualResourceList.IsValidResourceList(list.BaseType, list.BaseTemplate))
				{
					pageError.EncodedErrorText = SPHttpUtility.HtmlEncode(Resources.GetFormattedString("VariationsListCreateInvalidListType", list.Title));
				}
				else
				{
					MultiLingualResourceList multiLingualResourceList = new MultiLingualResourceList(list);
					foreach (VariationLabel spawnedLabel in cvs.SpawnedLabels)
					{
						if (!spawnedLabel.IsSource)
						{
							PublishingWeb publishingWeb2 = null;
							try
							{
								publishingWeb2 = publishingWeb.GetVariation(spawnedLabel);
								if (publishingWeb2 != null && multiLingualResourceList.GetVariation(publishingWeb2, spawnedLabel) == null)
								{
									AddLabelToTable(labelsTable, spawnedLabel, publishingWeb2.Url);
								}
							}
							finally
							{
								publishingWeb2?.Close();
							}
						}
					}
					if (string.IsNullOrEmpty(base.Request.QueryString["Source"]))
					{
						CancelUrl = multiLingualResourceList.RootFolderUrl;
					}
				}
			}
		});
		SetCreatedTargetsLabelInformation();
		if (labelsTable.Rows.Count == 0 && !createdLabelsSection.Visible)
		{
			pageTitleinTitlePage.Text = Resources.GetString("CreateVariationNoLabelsTitle");
			pageDescription.Text = Resources.GetString("CreateVariationListNoLabelsDescription");
		}
	}

	private void SetCreatedTargetsLabelInformation()
	{
		DataTable createdTargetLabelsTable = new DataTable();
		try
		{
			createdTargetLabelsTable.Locale = CultureInfo.InvariantCulture;
			createdTargetLabelsTable.Columns.Add(new DataColumn("LabelName", typeof(string)));
			createdTargetLabelsTable.Columns.Add(new DataColumn("DisplayName", typeof(string)));
			createdTargetLabelsTable.Columns.Add(new DataColumn("TargetUrl", typeof(string)));
			createdTargetLabelsTable.Columns.Add(new DataColumn("ListSettingsUrl", typeof(string)));
			createdTargetLabelsTable.Columns.Add(new DataColumn("Status", typeof(string)));
			ObjectSerializer sourceListObj = ObjectSerializer.GetObjectSerializer(sourceId);
			if (sourceListObj == null || sourceListObj.Type != "SPList" || sourceListObj.List == null)
			{
				return;
			}
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(sourceListObj.Site.ID);
				using SPWeb web = sPSite.OpenWeb(sourceListObj.Web.ID);
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
				if (publishingWeb != null && publishingWeb.IsInVariationSourceHierarchy)
				{
					SPList list = sourceListObj.List;
					if (MultiLingualResourceList.IsValidResourceList(list.BaseType, list.BaseTemplate))
					{
						MultiLingualResourceList multiLingualResourceList = new MultiLingualResourceList(list);
						SPList relationshipList = RelationshipListUtility.GetRelationshipList(sPSite.RootWeb);
						{
							foreach (VariationLabel spawnedLabel in cvs.SpawnedLabels)
							{
								if (!spawnedLabel.IsSource)
								{
									PublishingWeb publishingWeb2 = null;
									try
									{
										publishingWeb2 = publishingWeb.GetVariation(spawnedLabel);
										if (publishingWeb2 != null)
										{
											SPList variation = multiLingualResourceList.GetVariation(publishingWeb2, spawnedLabel);
											if (variation != null)
											{
												MultiLingualResourceList multiLingualResourceList2 = new MultiLingualResourceList(variation);
												SPListItem relationshipEntryWithGroupIdAndVariationLabelId = RelationshipListUtility.GetRelationshipEntryWithGroupIdAndVariationLabelId(relationshipList, multiLingualResourceList2.VariationGroupId, spawnedLabel.ItemUniqueId);
												if (relationshipEntryWithGroupIdAndVariationLabelId != null)
												{
													DataRow dataRow = createdTargetLabelsTable.NewRow();
													dataRow["DisplayName"] = spawnedLabel.DisplayName;
													dataRow["TargetUrl"] = multiLingualResourceList2.RootFolderUrl;
													dataRow["LabelName"] = spawnedLabel.Title;
													VariationCreationStatus variationCreationStatus = VariationCreationStatus.Invalid;
													object obj = relationshipEntryWithGroupIdAndVariationLabelId["Status"];
													if (obj != null && obj is int)
													{
														variationCreationStatus = (VariationCreationStatus)(int)obj;
													}
													if (variationCreationStatus != VariationCreationStatus.Pending && variationCreationStatus != VariationCreationStatus.PendingCreateHierarchies)
													{
														StringBuilder stringBuilder = new StringBuilder();
														if (DarkDeploymentUtility.IsFeatureEnabledEx(ExpFeatureId.SPPPLATVariationsSettingsUrl))
														{
															stringBuilder.Append(variation.ParentWebUrl);
															if (!variation.ParentWebUrl.EndsWith("/"))
															{
																stringBuilder.Append("/");
															}
														}
														else
														{
															stringBuilder.Append(CommonUtilities.GetSiteRelativeUrlFromFullUrl(spawnedLabel.TopWebUrl));
															stringBuilder.Append("/");
														}
														stringBuilder.Append(SPUtility.GetLayoutsFolder(SPContext.Current.Site));
														stringBuilder.Append("/VariationsListSettings.aspx?List={");
														stringBuilder.Append(variation.ID.ToString());
														stringBuilder.Append("}&Source=");
														StringBuilder stringBuilder2 = new StringBuilder();
														stringBuilder2.Append(publishingWeb.Url);
														stringBuilder2.Append("/");
														stringBuilder2.Append(SPUtility.GetLayoutsFolder(SPContext.Current.Site));
														stringBuilder2.Append("/VariationsListSettings.aspx?List={");
														stringBuilder2.Append(list.ID.ToString());
														stringBuilder2.Append("}");
														stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(stringBuilder2.ToString()));
														dataRow["ListSettingsUrl"] = stringBuilder.ToString();
														if (multiLingualResourceList2.IsReceivingUpdates)
														{
															dataRow["Status"] = SPHttpUtility.HtmlEncode(Resources.GetString("VariationListSyncing"));
														}
														else
														{
															dataRow["Status"] = SPHttpUtility.HtmlEncode(Resources.GetString("VariationListNotSyncing"));
														}
													}
													else
													{
														dataRow["ListSettingsUrl"] = string.Empty;
														dataRow["Status"] = SPHttpUtility.HtmlEncode(Resources.GetString("VariationListPending"));
													}
													createdTargetLabelsTable.Rows.Add(dataRow);
												}
											}
										}
									}
									finally
									{
										publishingWeb2?.Close();
									}
								}
							}
							return;
						}
					}
				}
			});
			if (createdTargetLabelsTable.Rows.Count > 0)
			{
				createdLabelsSection.Visible = true;
				createdLabelsGridView.DataSource = createdTargetLabelsTable;
				createdLabelsGridView.DataBind();
			}
			else
			{
				createdLabelsSection.Visible = false;
			}
		}
		finally
		{
			if (createdTargetLabelsTable != null)
			{
				((IDisposable)createdTargetLabelsTable).Dispose();
			}
		}
	}

	private void PerformListLabelAction(ReadOnlyCollection<VariationLabel> labels)
	{
		ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(sourceId);
		MultiLingualResourceList multiLingualResourceList = new MultiLingualResourceList(objectSerializer.List);
		if (!multiLingualResourceList.MultiLingualResource)
		{
			MultiLingualResourceList.NominateResource(objectSerializer.List, updateRootFolder: true);
			multiLingualResourceList = new MultiLingualResourceList(objectSerializer.List);
		}
		string url = base.CurrentPublishingWeb.Url;
		VariationWorkItemHelper.EnqueueCreateListWorkItem(SPContext.Current.Site, SPContext.Current.Web, multiLingualResourceList, isCreateHierarchies: false, labels);
		string secondPart = string.Format(CultureInfo.InvariantCulture, SubmitVariationsPage.submitVariationsPageUrl, new object[3]
		{
			SPHttpUtility.UrlKeyValueEncode(base.Request.QueryString["Source"]),
			SPHttpUtility.UrlKeyValueEncode(SubmitVariationsPage.submitVariationTypeCreateList),
			SPHttpUtility.UrlKeyValueEncode(url)
		});
		secondPart = CommonUtilities.ConcatUrls(SPUtility.GetWebLayoutsFolder(base.Web), secondPart);
		SPUtility.Redirect(secondPart, SPRedirectFlags.Default, Context);
	}

	private void SetWebLabelInformation(DataTable labelsTable)
	{
		if (!base.CurrentPublishingWeb.IsInVariationSourceHierarchy)
		{
			pageError.EncodedErrorText = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewVariationsPageNotInSourceHierarchyError"));
			return;
		}
		ReadOnlyCollection<VariationLabel> readOnlyCollection = null;
		readOnlyCollection = ((!base.CurrentPublishingWeb.IsVariationTopWeb(cvs, checkStandalone: true)) ? cvs.SpawnedLabels : cvs.Labels);
		if (readOnlyCollection != null)
		{
			SortedList sortedList = new SortedList(new Comparer(new CultureInfo(Convert.ToInt32(CommonUtilities.GetCurrentUserOrWebCollationLCID(SPContext.Current.Web)))));
			foreach (VariationLabel item in readOnlyCollection)
			{
				PublishingWeb publishingWeb = null;
				try
				{
					if (!item.IsSource)
					{
						publishingWeb = base.CurrentPublishingWeb.GetVariation(item);
						if (publishingWeb == null)
						{
							sortedList.Add(item.Title, item);
						}
					}
				}
				finally
				{
					publishingWeb?.Close();
				}
			}
			foreach (VariationLabel value in sortedList.Values)
			{
				AddLabelToTable(labelsTable, value, string.Empty);
			}
		}
		if (labelsTable.Rows.Count == 0)
		{
			pageTitleinTitlePage.Text = Resources.GetString("CreateVariationSiteNoLabelsTitle");
			pageDescription.Text = Resources.GetString("CreateVariationSiteNoLabels");
		}
	}

	private void PerformWebLabelAction(ReadOnlyCollection<VariationLabel> labels)
	{
		string url = base.CurrentPublishingWeb.Url;
		VariationWorkItemHelper.EnqueueCreateSiteJobs(base.Web, labels, cvs);
		string secondPart = string.Format(CultureInfo.InvariantCulture, SubmitVariationsPage.submitVariationsPageUrl, new object[3]
		{
			SPHttpUtility.UrlKeyValueEncode(base.Request.QueryString["Source"]),
			SPHttpUtility.UrlKeyValueEncode(SubmitVariationsPage.submitVariationTypeCreateSite),
			SPHttpUtility.UrlKeyValueEncode(url)
		});
		secondPart = CommonUtilities.ConcatUrls(SPUtility.GetWebLayoutsFolder(base.Web), secondPart);
		SPUtility.Redirect(secondPart, SPRedirectFlags.Default, Context);
	}

	private bool GetSourceId()
	{
		string value = base.Request.QueryString["VariationsPageBase"];
		if (!string.IsNullOrEmpty(value))
		{
			sourceId = value;
		}
		return !string.IsNullOrEmpty(sourceId);
	}

	private static void AddLabelToTable(DataTable labelsTable, VariationLabel label, string targetUrl)
	{
		DataRow dataRow = labelsTable.NewRow();
		dataRow["DisplayName"] = label.DisplayName;
		dataRow["TargetUrl"] = targetUrl;
		dataRow["LabelName"] = label.Title;
		dataRow["LabelId"] = label.ItemUniqueId.ToString("N", CultureInfo.InvariantCulture);
		labelsTable.Rows.Add(dataRow);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		string text = base.Request.QueryString["mode"];
		if (!string.IsNullOrEmpty(text))
		{
			if (string.CompareOrdinal(text, "list") == 0 && GetSourceId())
			{
				setLabelInformationDelegate = SetListLabelInformation;
				performLabelActionDelegate = PerformListLabelAction;
				selectLabelsSection.Description = Resources.GetString("CreateVariationListSectionDescription");
				createdLabelsSection.Title = Resources.GetString("CreateVariationCreatedTargetsSectionHeader");
				createdLabelsSection.Description = Resources.GetString("CreateVariationCreatedTargetsSectionDescription");
			}
			else if (string.CompareOrdinal(text, "web") == 0)
			{
				setLabelInformationDelegate = SetWebLabelInformation;
				performLabelActionDelegate = PerformWebLabelAction;
				selectLabelsSection.Description = Resources.GetString("CreateVariationSiteSectionDescription");
			}
		}
		else if (GetSourceId())
		{
			setLabelInformationDelegate = SetPageLabelInformation;
			performLabelActionDelegate = PerformPageLabelAction;
			selectLabelsSection.Description = Resources.GetString("CreateVariationPageSectionDescription");
		}
		if (performLabelActionDelegate != null)
		{
			cvs = CachedVariationSettings.CreateVariationSettings(base.Site, SPContext.Current.Site.Zone, forceRefresh: false);
		}
		pageTitleinTitlePage.Text = HttpContext.GetGlobalResourceObject("cms", "createvariationpage_titleintitlearea", CultureInfo.CurrentCulture).ToString();
		selectLabelsSection.Title = Resources.GetString("CreateVariationLabelSectionHeader");
		if (base.IsPostBack)
		{
			return;
		}
		CancelUrl = base.Request.QueryString["Source"];
		buttonCreateVariations.Enabled = false;
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add(new DataColumn("LabelName", typeof(string)));
		dataTable.Columns.Add(new DataColumn("DisplayName", typeof(string)));
		dataTable.Columns.Add(new DataColumn("TargetUrl", typeof(string)));
		dataTable.Columns.Add(new DataColumn("LabelId", typeof(string)));
		if (setLabelInformationDelegate != null)
		{
			setLabelInformationDelegate(dataTable);
		}
		if (dataTable.Rows.Count > 0)
		{
			labelsGridView.DataSource = dataTable;
			labelsGridView.DataBind();
			{
				foreach (GridViewRow row in labelsGridView.Rows)
				{
					HyperLink hyperLink = row.FindControl("targetLink") as HyperLink;
					Label label = row.FindControl("targetLabel") as Label;
					if (hyperLink != null && label != null)
					{
						label.Visible = false;
					}
					if (hyperLink != null && string.IsNullOrEmpty(hyperLink.NavigateUrl))
					{
						hyperLink.Enabled = false;
						hyperLink.Visible = false;
						label.Visible = true;
					}
				}
				return;
			}
		}
		selectLabelsSection.Visible = false;
		buttonCreateVariations.Visible = false;
		buttonCancel.Text = SPResource.GetString(CultureInfo.CurrentCulture, "PageStateOkButton");
	}

	protected void ButtonCreateVariationsClick(object sender, EventArgs e)
	{
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		if (!base.IsValid)
		{
			return;
		}
		List<VariationLabel> list = new List<VariationLabel>();
		foreach (GridViewRow row in labelsGridView.Rows)
		{
			CheckBox checkBox = row.FindControl("selectLabel") as CheckBox;
			Label label = row.FindControl("labelGuid") as Label;
			if (checkBox != null && checkBox.Checked && cvs.LabelDictionary.ContainsKey(label.Text))
			{
				list.Add(cvs.LabelDictionary[label.Text]);
			}
		}
		if (performLabelActionDelegate != null)
		{
			performLabelActionDelegate(new ReadOnlyCollection<VariationLabel>(list));
		}
	}
}
