using System.Reflection;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.States;

[Obfuscation(Exclude = true, Feature = "all", StripAfterObfuscation = true, ApplyToMembers = true)]
internal class AssetPickerContainerState : AssetPickerBaseState
{
	public override void Configure(SMObjectList objectlist)
	{
		base.SelectionFormatMask = "<input type=\"checkbox\" Name=\"SMItem\" ID=\"{0}\" Value=\"{0}\" style=\"DISPLAY: NONE\">";
		base.HideSelectAllFormatMask = true;
		ULS.SendTraceTag(913275233u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Configuring the object list in AssetPickerContainerState");
		base.Configure(objectlist);
		if (objectlist != null)
		{
			objectlist.DataSource.ViewName = "ContainerView";
			InitGridView(objectlist.ObjectGridView);
			objectlist.ObjectGridView.DataSourceID = objectlist.DataSource.ID;
			columnVisibility(objectlist.ObjectGridView);
			InitGridViewStyle(objectlist.ObjectGridView);
		}
	}

	protected override void InitGridView(GridView grid)
	{
		if (grid == null)
		{
			return;
		}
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
		SmtAssetPickerImageTemplate itemTemplate = new SmtAssetPickerImageTemplate();
		SmtTypeImageHeaderTemplate smtTypeImageHeaderTemplate = new SmtTypeImageHeaderTemplate();
		sMObjectList.DataSource.ColumnDefinitions = new SmtContainerColumnDefinitionCollection();
		for (int i = sMObjectList.DataSource.ColumnDefinitions.MandatoryColumnCount; i < sMObjectList.DataSource.ColumnDefinitions.Count; i = checked(i + 1))
		{
			string text = sMObjectList.DataSource.ColumnDefinitions[i];
			string internalName = sMObjectList.DataSource.ColumnDefinitions.GetInternalName(text);
			if (internalName.Equals("TypeImage"))
			{
				TemplateField templateField = new TemplateField();
				templateField.HeaderText = text;
				smtTypeImageHeaderTemplate.Text = text;
				templateField.HeaderTemplate = smtTypeImageHeaderTemplate;
				templateField.ItemTemplate = itemTemplate;
				templateField.ShowHeader = true;
				templateField.FooterText = string.Empty;
				grid.Columns.Add(templateField);
				continue;
			}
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
			boundField.ItemStyle.VerticalAlign = VerticalAlign.Bottom;
			boundField.NullDisplayText = string.Empty;
			boundField.ReadOnly = false;
			boundField.ShowHeader = true;
			boundField.FooterText = string.Empty;
			boundField.HtmlEncode = true;
			grid.Columns.Add(boundField);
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
			if (grid.Columns[i].HeaderText.Equals(Resources.GetString("SmtOLContainerTypeId")))
			{
				grid.Columns[i].Visible = false;
			}
			else if (grid.Columns[i].HeaderText.Equals("Category"))
			{
				grid.Columns[i].Visible = false;
			}
		}
	}
}
