using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class ReusableTextPickerPage : UnsecuredLayoutsPageBase, IPostBackEventHandler
{
	protected Literal viewMenuLabel;

	protected Microsoft.SharePoint.WebControls.Menu viewMenu;

	protected MenuTemplate viewMenuTemplate;

	protected SPToolBarButton manageListToolBarButton;

	protected SPToolBarButton moveUpOneFolderToolBarButton;

	protected SPToolBarButton refreshToolBarButton;

	protected SPGridView gridView;

	protected SPDataSource dataSource;

	private SPView currentView;

	private SPList reusableTextList;

	protected string CurrentViewName
	{
		get
		{
			return (string)ViewState["CurrentViewName"];
		}
		set
		{
			ViewState["CurrentViewName"] = value;
			currentView = null;
		}
	}

	protected SPView CurrentView
	{
		get
		{
			string currentViewName = CurrentViewName;
			if (currentView != null && currentView.Title == currentViewName)
			{
				return currentView;
			}
			SPList sPList = GetReusableTextList();
			if (!string.IsNullOrEmpty(currentViewName))
			{
				try
				{
					currentView = sPList.Views[currentViewName];
				}
				catch (ArgumentException)
				{
					currentView = null;
				}
			}
			if (currentView == null)
			{
				currentView = sPList.DefaultView;
				if (currentView == null)
				{
					currentView = sPList.Views[0];
				}
			}
			SPView sPView = currentView;
			CurrentViewName = currentView.Title;
			currentView = sPView;
			return currentView;
		}
	}

	protected Guid CurrentFolderId
	{
		get
		{
			if (ViewState["CurrentFolderId"] is string g)
			{
				return new Guid(g);
			}
			return Guid.Empty;
		}
		set
		{
			ViewState["CurrentFolderId"] = value.ToString();
		}
	}

	protected override void OnInit(EventArgs args)
	{
		gridView.AllowGrouping = true;
		dataSource.Selecting += DataSourceSelectingHandler;
		moveUpOneFolderToolBarButton.Command += MoveUpOneFolderToolBarButtonCommandHandler;
		refreshToolBarButton.Command += RefreshToolBarButtonCommandHandler;
		refreshToolBarButton.CommandName = "Refresh";
		if (base.Site.IsSmallBusinessWebsite())
		{
			HttpContext.Current.Items.Add("ThemeOverride", "none");
		}
		base.OnInit(args);
	}

	protected override void OnLoad(EventArgs args)
	{
		if (Page.Master is DialogMaster { OkButton: var okButton } dialogMaster)
		{
			okButton.Attributes.Add("onclick", "OkButton_OnClick();");
			okButton.Enabled = false;
			dialogMaster.StrictMode = SPUtility.IsCompatibilityLevel15Up;
		}
		SPList sPList = GetReusableTextList();
		Parameter parameter = new Parameter("ListId", TypeCode.String, sPList.ID.ToString());
		dataSource.SelectParameters.Add(parameter);
		if (sPList.Views.Count <= 0)
		{
			viewMenuLabel.Visible = false;
			viewMenu.Visible = false;
			viewMenuTemplate.Visible = false;
		}
		else
		{
			manageListToolBarButton.OnClientClick = "window.open('" + SPHttpUtility.EcmaScriptStringLiteralEncode(CurrentView.ServerRelativeUrl) + "', '_blank')";
			viewMenu.Text = CurrentViewName;
			foreach (SPView view in sPList.Views)
			{
				MenuItemTemplate menuItemTemplate = new MenuItemTemplate(view.Title);
				menuItemTemplate.ID = view.ID.ToString();
				viewMenuTemplate.Controls.Add(menuItemTemplate);
				if (view.Title == CurrentViewName)
				{
					viewMenu.CheckedMenuItems.Add(menuItemTemplate);
				}
				menuItemTemplate.ClientOnClickScript = base.ClientScript.GetPostBackEventReference(this, "ChangeToView;" + view.Title.Replace(";", "__%59__"));
			}
			ConfigureGridViewFromView(CurrentView);
		}
		base.OnLoad(args);
	}

	protected void ConfigureGridViewFromView(SPView view)
	{
		checked
		{
			for (int i = 0; i < gridView.Columns.Count; i++)
			{
				if (gridView.Columns[i] is ReusableTextTemplateField reusableTextTemplateField)
				{
					reusableTextTemplateField.Visible = true;
					reusableTextTemplateField.HeaderText = RootProvisioner.ReusableTextListName;
				}
				else
				{
					gridView.Columns.RemoveAt(i);
					i--;
				}
			}
			SPViewUtility sPViewUtility = SPViewUtility.Create(view);
			gridView.AllowPaging = sPViewUtility.IsPaged;
			gridView.PageSize = sPViewUtility.PageSize;
			gridView.AllowGrouping = sPViewUtility.IsGrouped;
			SPList sPList = GetReusableTextList();
			if (sPViewUtility.IsGrouped)
			{
				string name = sPViewUtility.GroupByFields[0].Name;
				SPField fieldByInternalName = sPList.Fields.GetFieldByInternalName(name);
				gridView.GroupField = name;
				gridView.GroupFieldDisplayName = fieldByInternalName.Title;
			}
			string text = view.Query;
			if (text.IndexOf("<query>", StringComparison.OrdinalIgnoreCase) < 0)
			{
				text = "<query>" + text + "</query>";
			}
			dataSource.SelectCommand = text;
			bool flag = false;
			foreach (string viewField in view.ViewFields)
			{
				SPField fieldFromInternalName = SPFieldUtility.GetFieldFromInternalName(sPList.Fields, viewField);
				if (fieldFromInternalName == null)
				{
					continue;
				}
				if (fieldFromInternalName.InternalName == "ReusableText" || fieldFromInternalName.InternalName == "ReusableHtml")
				{
					flag = true;
					continue;
				}
				DataControlField dataControlField = null;
				if (fieldFromInternalName.Id == SPBuiltInFieldId.DocIcon)
				{
					ReusableTextBoundField reusableTextBoundField = new ReusableTextBoundField();
					reusableTextBoundField.DataField = fieldFromInternalName.InternalName;
					reusableTextBoundField.HeaderStyle.Width = new Unit("0 px", CultureInfo.InvariantCulture);
					reusableTextBoundField.ItemStyle.Width = new Unit("0 px", CultureInfo.InvariantCulture);
					dataControlField = reusableTextBoundField;
				}
				else if (fieldFromInternalName.Id == SPBuiltInFieldId.LinkTitle || fieldFromInternalName.Id == SPBuiltInFieldId.LinkTitleNoMenu)
				{
					ReusableTextBoundField reusableTextBoundField2 = new ReusableTextBoundField();
					reusableTextBoundField2.DataField = "__spName";
					reusableTextBoundField2.HeaderText = fieldFromInternalName.Title;
					dataControlField = reusableTextBoundField2;
				}
				else
				{
					SPBoundField sPBoundField = new SPBoundField();
					sPBoundField.DataField = fieldFromInternalName.InternalName;
					sPBoundField.HeaderText = fieldFromInternalName.Title;
					dataControlField = sPBoundField;
				}
				if (flag)
				{
					gridView.Columns.Add(dataControlField);
				}
				else
				{
					gridView.Columns.Insert(gridView.Columns.Count - 1, dataControlField);
				}
			}
			if (!flag)
			{
				ReusableTextTemplateField reusableTextTemplateField2 = gridView.Columns[gridView.Columns.Count - 1] as ReusableTextTemplateField;
				reusableTextTemplateField2.Visible = false;
			}
		}
	}

	protected void DataSourceSelectingHandler(object sender, EventArgs arguments)
	{
		if (CurrentFolderId != Guid.Empty)
		{
			dataSource.SelectParameters.Add(new Parameter("FolderId", TypeCode.String, CurrentFolderId.ToString()));
			moveUpOneFolderToolBarButton.Visible = true;
			moveUpOneFolderToolBarButton.CommandName = "UpToParent";
			moveUpOneFolderToolBarButton.CommandArgument = CurrentFolderId.ToString();
			return;
		}
		checked
		{
			for (int i = 0; i < dataSource.SelectParameters.Count; i++)
			{
				Parameter parameter = dataSource.SelectParameters[i];
				if (parameter.Name == "FolderId")
				{
					dataSource.SelectParameters.RemoveAt(i);
					i--;
				}
			}
			moveUpOneFolderToolBarButton.Visible = false;
		}
	}

	protected void MoveUpOneFolderToolBarButtonCommandHandler(object sender, CommandEventArgs arguments)
	{
		if (string.Compare(arguments.CommandName, "UpToParent", StringComparison.OrdinalIgnoreCase) == 0)
		{
			ChangeToFolderOfParent(new Guid(arguments.CommandArgument.ToString()));
		}
	}

	protected void RefreshToolBarButtonCommandHandler(object sender, CommandEventArgs arguments)
	{
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		if (string.IsNullOrEmpty(eventArgument))
		{
			return;
		}
		string[] array = eventArgument.Split(';');
		if (array.Length == 2)
		{
			string strA = array[0];
			string text = array[1];
			if (string.Compare(strA, "changetoview", StringComparison.OrdinalIgnoreCase) == 0)
			{
				ChangeToView(text);
			}
			else if (string.Compare(strA, "movetofolder", StringComparison.OrdinalIgnoreCase) == 0)
			{
				ChangeToFolder(new Guid(text));
			}
			else if (string.Compare(strA, "uptoparent", StringComparison.OrdinalIgnoreCase) == 0)
			{
				ChangeToFolderOfParent(new Guid(text));
			}
		}
	}

	private void ChangeToView(string viewName)
	{
		CurrentViewName = viewName.Replace("__%59__", ";");
		viewMenu.Text = CurrentViewName;
		ConfigureGridViewFromView(CurrentView);
		viewMenu.CheckedMenuItems.Clear();
		foreach (Control control in viewMenuTemplate.Controls)
		{
			if (control is MenuItemTemplate menuItemTemplate && menuItemTemplate.Text == CurrentView.Title)
			{
				viewMenu.CheckedMenuItems.Add(menuItemTemplate);
				break;
			}
		}
		gridView.DataBind();
	}

	private void ChangeToFolder(Guid newFolderId)
	{
		try
		{
			CurrentFolderId = newFolderId;
			gridView.DataBind();
		}
		catch (FileNotFoundException)
		{
			CurrentFolderId = Guid.Empty;
		}
	}

	private static SPListItem TryGetItemByUniqueId(SPList list, Guid id)
	{
		try
		{
			return list.GetItemByUniqueId(id);
		}
		catch
		{
			return null;
		}
	}

	private static SPFolder TryGetFolderByUniqueId(SPList list, Guid folderId)
	{
		SPListItem sPListItem = TryGetItemByUniqueId(list, folderId);
		if (sPListItem != null && sPListItem.FileSystemObjectType == SPFileSystemObjectType.Folder)
		{
			return sPListItem.Folder;
		}
		return null;
	}

	private void ChangeToFolderOfParent(Guid childFolderId)
	{
		SPList list = GetReusableTextList();
		SPFolder sPFolder = TryGetFolderByUniqueId(list, childFolderId)?.ParentFolder;
		if (sPFolder == null)
		{
			ChangeToFolder(Guid.Empty);
		}
		else if (sPFolder.Item == null)
		{
			ChangeToFolder(Guid.Empty);
		}
		else
		{
			ChangeToFolder(sPFolder.UniqueId);
		}
	}

	private SPList GetReusableTextList()
	{
		if (reusableTextList == null)
		{
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(SPContext.Current.Site.RootWeb);
			reusableTextList = CommonUtilities.GetListByInternalID(SPContext.Current.Site.RootWeb, publishingWeb.SiteCollectionReusableContentListId);
		}
		return reusableTextList;
	}
}
