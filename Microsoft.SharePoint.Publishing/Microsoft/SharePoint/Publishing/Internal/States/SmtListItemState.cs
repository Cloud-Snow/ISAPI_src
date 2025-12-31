using System;
using System.IO;
using System.Reflection;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.States;

[Obfuscation(Exclude = true, Feature = "all", StripAfterObfuscation = true, ApplyToMembers = true)]
internal class SmtListItemState : SmtState
{
	public override void Configure(SMObjectList objectlist)
	{
		ULS.SendTraceTag(876114787u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "SmtListItemState.Configure");
		base.Configure(objectlist);
		if (objectlist == null)
		{
			return;
		}
		if (SmtState.GetContextList(objectlist) == null)
		{
			HandleErrors(objectlist, new ArgumentException(Resources.GetString("SmtFolderError")));
		}
		else
		{
			try
			{
				objectlist.ListViewName = SmtState.NewListViewName(objectlist);
				initToolbar(objectlist.ObjectToolbar);
				objectlist.DataSource.ViewName = "ListItemView";
				InitGridView(objectlist.ObjectGridView);
				InitGridViewStyle(objectlist.ObjectGridView);
				columnVisibility(objectlist.ObjectGridView);
			}
			catch (InvalidDataException ex)
			{
				HandleErrors(objectlist, ex);
				objectlist.ObjectGridView.DataSourceID = objectlist.DataSource.ID;
			}
			catch (SPException ex2)
			{
				HandleErrors(objectlist, ex2);
			}
			catch (NullReferenceException ex3)
			{
				HandleErrors(objectlist, ex3);
			}
			catch (ArgumentException ex4)
			{
				HandleErrors(objectlist, ex4);
			}
		}
		objectlist.ObjectGridView.DataSourceID = objectlist.DataSource.ID;
	}

	protected override void InitGridView(GridView grid)
	{
		base.InitGridView(grid);
		SMObjectList cachedObjectListControl = base.CachedObjectListControl;
		if (cachedObjectListControl == null)
		{
			return;
		}
		SPList contextList = SmtState.GetContextList(cachedObjectListControl);
		string listViewName = cachedObjectListControl.ListViewName;
		if (contextList == null || string.IsNullOrEmpty(listViewName))
		{
			throw new InvalidDataException(Resources.GetString("SmtFolderError"));
		}
		if (contextList.Views[listViewName].ViewFields.Count == 0)
		{
			throw new InvalidDataException(Resources.GetFormattedString("SmtViewHasNoFields", listViewName, contextList.Title));
		}
		if (!string.IsNullOrEmpty(cachedObjectListControl.LROContext))
		{
			cachedObjectListControl.DataSource.ColumnDefinitions = new LroLogsColumnDefinitionCollection();
			EnableMenu = false;
		}
		else
		{
			cachedObjectListControl.DataSource.ColumnDefinitions = new SmtListColumnDefinitionCollection(contextList, listViewName);
		}
		SmtTypeImageTemplate itemTemplate = new SmtTypeImageTemplate();
		for (int i = cachedObjectListControl.DataSource.ColumnDefinitions.MandatoryColumnCount; i < cachedObjectListControl.DataSource.ColumnDefinitions.Count; i = checked(i + 1))
		{
			string text = cachedObjectListControl.DataSource.ColumnDefinitions[i];
			string internalName = cachedObjectListControl.DataSource.ColumnDefinitions.GetInternalName(text);
			if (internalName.Equals("DocIcon"))
			{
				TemplateField templateField = new TemplateField();
				templateField.HeaderText = text;
				templateField.SortExpression = internalName;
				templateField.ItemTemplate = itemTemplate;
				templateField.ShowHeader = true;
				templateField.FooterText = string.Empty;
				grid.Columns.Add(templateField);
			}
			else
			{
				SmtState.AddBoundField(grid, internalName, text, cachedObjectListControl.DataSource.ColumnDefinitions);
			}
		}
	}

	private void initToolbar(Toolbar toolbar)
	{
		if (toolbar == null || toolbar.Initialized)
		{
			return;
		}
		SMObjectList cachedObjectListControl = base.CachedObjectListControl;
		if (cachedObjectListControl == null)
		{
			return;
		}
		objectlistSelectionMode = ((cachedObjectListControl.SecondaryPurpose == "SmtViewRelatedSource" && cachedObjectListControl.IsParentPageInRelatedMode) ? "SMRadioItem" : "SMItem");
		ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(cachedObjectListControl.SiteContext, cachedObjectListControl.SmtContext);
		if (!objectSerializer.IsAtRoot)
		{
			AddButton(toolbar, "Up");
		}
		if (string.IsNullOrEmpty(cachedObjectListControl.SourceParameter))
		{
			cachedObjectListControl.SourceParameter = cachedObjectListControl.SmtContextManager.BuildSourceQuery(cachedObjectListControl.SmtContext, smtContextExpanded: true);
		}
		if (objectSerializer.List.DoesUserHavePermissions(SPBasePermissions.AddListItems))
		{
			if (objectSerializer.Type == "SPFolder" || (objectSerializer.Type == "SPList" && objectSerializer.List.EnableFolderCreation))
			{
				AddButton(toolbar, "NewItemFolder");
			}
			else
			{
				string scriptLiteralToEncode = SmtUrlGenerator.GetListNewItemLink(objectSerializer) + cachedObjectListControl.SourceParameter;
				string script = "window.open('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "','_self')";
				AddButton(toolbar, "NewItem", script);
			}
		}
		ToolBarDropDownItem toolBarDropDownItem = new ToolBarDropDownItem();
		toolBarDropDownItem.ID = "_Move";
		toolBarDropDownItem.Text = Resources.GetString("SmtMoveTitle");
		toolBarDropDownItem.ImageUrl = SMObjectList.IconMove;
		toolBarDropDownItem.Description = Resources.GetString("SmtMoveDescription");
		toolBarDropDownItem.ClientOnClickScript = "SmtToolbarMove('" + cachedObjectListControl.UniqueID + "' , '" + objectlistSelectionMode + "')";
		base.ActionItems.Add(toolBarDropDownItem);
		AddButton(toolbar, "SmtAction");
		AddButton(toolbar, "Settings");
		AddButton(toolbar, "ViewRelated");
		string empty = string.Empty;
		AddButton(toolbar, "ViewSelection", empty);
		toolbar.Visible = cachedObjectListControl.Visible;
		toolbar.Initialized = true;
	}

	private static void columnVisibility(GridView grid)
	{
		if (grid == null)
		{
			return;
		}
		for (int i = 1; i < grid.Columns.Count; i = checked(i + 1))
		{
			if (grid.Columns[i].HeaderText.Equals("Category"))
			{
				grid.Columns[i].Visible = false;
			}
			else if (grid.Columns[i].HeaderText.Equals(Resources.GetString("SmtOLContainerTypeId")))
			{
				grid.Columns[i].Visible = false;
			}
		}
	}
}
