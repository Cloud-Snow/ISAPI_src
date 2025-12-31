using System;
using System.Reflection;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.States;

[Obfuscation(Exclude = true, Feature = "all", StripAfterObfuscation = true, ApplyToMembers = true)]
internal class SmtViewRelatedState : SmtState
{
	public override void Configure(SMObjectList objectlist)
	{
		ULS.SendTraceTag(876114789u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "SmtViewRelatedState.Configure");
		if (objectlist == null)
		{
			return;
		}
		try
		{
			objectlist.DataSource.ViewName = "ViewRelatedView";
			if (!objectlist.IsParentPageInRelatedMode || string.IsNullOrEmpty(objectlist.SmtContext))
			{
				objectlist.ObjectGridView.DataSourceID = string.Empty;
				return;
			}
			objectlist.DataSource.PageSize = objectlist.PageSize;
			objectlist.DataSource.CancelPaging = objectlist.CancelPageOperation;
			objectlist.DataSource.CancelSorting = objectlist.CancelSortOperation;
			base.Configure(objectlist);
			initToolbar(objectlist.ObjectToolbar);
			InitGridView(objectlist.ObjectGridView);
			InitGridViewStyle(objectlist.ObjectGridView);
		}
		catch (SPException ex)
		{
			HandleErrors(objectlist, ex);
		}
		catch (NullReferenceException ex2)
		{
			HandleErrors(objectlist, ex2);
		}
		catch (ArgumentException ex3)
		{
			HandleErrors(objectlist, ex3);
		}
		objectlist.ObjectGridView.DataSourceID = objectlist.DataSource.ID;
		objectlist.ObjectGridView.DataSource = null;
	}

	private void initToolbar(Toolbar toolbar)
	{
		if (toolbar != null && !toolbar.Initialized)
		{
			SMObjectList cachedObjectListControl = base.CachedObjectListControl;
			if (cachedObjectListControl != null)
			{
				objectlistSelectionMode = "SMItem";
				AddButton(toolbar, "SmtAction");
				toolbar.Visible = cachedObjectListControl.Visible;
				toolbar.Initialized = true;
			}
		}
	}

	protected override void InitGridView(GridView grid)
	{
		if (grid == null)
		{
			return;
		}
		base.InitGridView(grid);
		SMObjectList cachedObjectListControl = base.CachedObjectListControl;
		if (cachedObjectListControl == null)
		{
			return;
		}
		SmtTypeImageTemplate itemTemplate = new SmtTypeImageTemplate();
		cachedObjectListControl.DataSource.ColumnDefinitions = new SmtViewRelatedColumnDefinitionCollection();
		for (int i = cachedObjectListControl.DataSource.ColumnDefinitions.MandatoryColumnCount; i < cachedObjectListControl.DataSource.ColumnDefinitions.Count; i = checked(i + 1))
		{
			string text = cachedObjectListControl.DataSource.ColumnDefinitions[i];
			string internalName = cachedObjectListControl.DataSource.ColumnDefinitions.GetInternalName(text);
			if (internalName.Equals("TypeImage"))
			{
				TemplateField templateField = new TemplateField();
				templateField.HeaderText = text;
				templateField.ItemTemplate = itemTemplate;
				templateField.ShowHeader = true;
				templateField.SortExpression = internalName;
				templateField.FooterText = string.Empty;
				grid.Columns.Add(templateField);
			}
			else
			{
				SmtState.AddBoundField(grid, internalName, text, cachedObjectListControl.DataSource.ColumnDefinitions);
			}
		}
		columnVisibility(grid);
	}

	private static void columnVisibility(GridView grid)
	{
		if (grid == null)
		{
			return;
		}
		for (int i = 1; i < grid.Columns.Count; i = checked(i + 1))
		{
			if (grid.Columns[i].HeaderText.Equals(Resources.GetString("SmtOLContainerTypeId")))
			{
				grid.Columns[i].Visible = false;
			}
		}
	}
}
