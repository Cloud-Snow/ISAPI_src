using System;
using System.Web.UI.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal sealed class ListViewEditor : FilterPropertyEditorControl<SpListFilterWebPart>
{
	private sealed class InternalEditor : GuidSelectPropertyEditor<SpListFilterWebPart>
	{
		private ListUrlEditor listEditor;

		public ListUrlEditor ListEditor => listEditor;

		public Guid SelectedViewId
		{
			get
			{
				return Value;
			}
			set
			{
				Value = value;
			}
		}

		public InternalEditor(ListUrlEditor urlEditor)
			: base("SP_view", required: true)
		{
			base.WebPartProperty = "ViewGuid";
			listEditor = urlEditor;
			ListUrlEditor listUrlEditor = listEditor;
			EventHandler value = delegate
			{
				Repopulate();
			};
			listUrlEditor.ListChanged += value;
		}

		protected override void AddListItems()
		{
			SPView sPView = null;
			SPSite site;
			SPList selectedList = listEditor.GetSelectedList(out site);
			if (selectedList == null)
			{
				return;
			}
			base.List.Items.Add(new ListItem(WCUtil.Text(htmlEncode: false, LocStringId.SharePointListFilter_FullListView), Guid.Empty.ToString("D")));
			using (site)
			{
				foreach (SPView view in selectedList.Views)
				{
					if (!view.Hidden && !view.PersonalView)
					{
						base.List.Items.Add(new ListItem(view.Title, view.ID.ToString("D")));
						if (sPView == null && view.DefaultView)
						{
							sPView = view;
						}
					}
				}
			}
			if (sPView != null)
			{
				SelectedViewId = sPView.ID;
			}
		}

		protected override DropDownList CreateEditControl()
		{
			DropDownList dropDownList = base.CreateEditControl();
			dropDownList.AutoPostBack = true;
			return dropDownList;
		}
	}

	public ListUrlEditor ListEditor => Editor.ListEditor;

	public Guid SelectedViewId => Editor.SelectedViewId;

	private new InternalEditor Editor => (InternalEditor)base.Editor;

	public event EventHandler ValueChanged
	{
		add
		{
			Editor.ValueChanged += value;
		}
		remove
		{
			Editor.ValueChanged -= value;
		}
	}

	public ListViewEditor(ListUrlEditor urlEditor)
		: base(WCUtil.Text(htmlEncode: false, LocStringId.Filters_ViewField), (ComposedPropertyEditor<SpListFilterWebPart>)new InternalEditor(urlEditor))
	{
		base.DisableWhenConnected = true;
	}
}
