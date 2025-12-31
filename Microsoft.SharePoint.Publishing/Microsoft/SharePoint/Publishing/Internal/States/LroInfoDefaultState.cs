using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.States;

internal class LroInfoDefaultState : SmtState
{
	public override void Configure(SMObjectList objectlist)
	{
		base.Configure(objectlist);
		if (objectlist != null)
		{
			initToolbar(objectlist.ObjectToolbar);
			EnableMenu = false;
			objectlist.DataSource.ViewName = "QueryResultsView";
			objectlist.DataSource.OverrideAndShowErrorReport = true;
			InitGridView(objectlist.ObjectGridView);
			InitGridViewStyle(objectlist.ObjectGridView);
			columnVisibility(objectlist.ObjectGridView);
			objectlist.ObjectGridView.DataSourceID = objectlist.DataSource.ID;
		}
	}

	protected override void InitGridView(GridView grid)
	{
		base.InitGridView(grid);
		if (!(grid.Parent is SMObjectList sMObjectList))
		{
			return;
		}
		ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(sMObjectList.SiteContext, sMObjectList.SmtContext);
		if (objectSerializer == null)
		{
			return;
		}
		if (string.IsNullOrEmpty(sMObjectList.LROContext))
		{
			sMObjectList.DataSource.ColumnDefinitions = new LroInfoColumnDefinitionCollection();
		}
		else
		{
			sMObjectList.DataSource.ColumnDefinitions = new LroLogsColumnDefinitionCollection();
		}
		sMObjectList.DataSource.ErrorContext = sMObjectList.LROContext;
		for (int i = sMObjectList.DataSource.ColumnDefinitions.MandatoryColumnCount; i < sMObjectList.DataSource.ColumnDefinitions.Count; i = checked(i + 1))
		{
			string text = sMObjectList.DataSource.ColumnDefinitions[i];
			string internalName = sMObjectList.DataSource.ColumnDefinitions.GetInternalName(text);
			BoundField boundField = new BoundField();
			boundField.HeaderText = text;
			boundField.DataField = internalName;
			boundField.SortExpression = internalName;
			switch (sMObjectList.DataSource.ColumnDefinitions.GetColumnType(text))
			{
			case SPFieldType.Integer:
			case SPFieldType.Counter:
			case SPFieldType.Number:
			case SPFieldType.Currency:
				boundField.ItemStyle.HorizontalAlign = HorizontalAlign.Right;
				break;
			}
			boundField.NullDisplayText = string.Empty;
			boundField.ReadOnly = false;
			boundField.ShowHeader = true;
			boundField.FooterText = string.Empty;
			boundField.HtmlEncode = true;
			grid.Columns.Add(boundField);
		}
	}

	protected override void InitGridViewStyle(GridView grid)
	{
		base.InitGridViewStyle(grid);
		PagerSettings pagerSettings = grid.PagerSettings;
		pagerSettings.Mode = PagerButtons.NextPrevious;
		pagerSettings.Position = PagerPosition.Top;
	}

	private void initToolbar(Toolbar toolbar)
	{
		if (toolbar != null && !toolbar.Initialized)
		{
			SMObjectList cachedObjectListControl = base.CachedObjectListControl;
			if (cachedObjectListControl != null)
			{
				AddDeleteListItemsButton(toolbar, null);
				toolbar.Visible = cachedObjectListControl.Visible;
				toolbar.Initialized = true;
			}
		}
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
		}
	}

	protected override int AddDeleteListItemsButton(Toolbar toolbar, string script)
	{
		SMObjectList cachedObjectListControl = base.CachedObjectListControl;
		if (cachedObjectListControl == null)
		{
			return -1;
		}
		if (string.IsNullOrEmpty(script))
		{
			script = "SmtDelete(null, '" + objectlistSelectionMode + "')";
		}
		string menuText = Resources.GetString("SmtDeleteTitle");
		string empty = string.Empty;
		string accessKey = Resources.GetString("SmtDeleteTitle").Substring(0, 1);
		string width = "120px";
		ToolbarButton toolbarButton = new ToolbarButton(cachedObjectListControl.ID + "SmtDelete", menuText, empty, accessKey, SMObjectList.IconDisabled, empty, null, width, displayState: true, enabledState: true, ToolbarButton.TriState.None);
		toolbarButton.AttachEvent("onclick", script);
		return toolbar.Add(toolbarButton);
	}
}
