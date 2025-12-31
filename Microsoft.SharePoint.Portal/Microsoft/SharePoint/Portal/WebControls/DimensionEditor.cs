using System;
using System.Web.UI.WebControls;
using Microsoft.AnalysisServices.AdomdClient;

namespace Microsoft.SharePoint.Portal.WebControls;

internal sealed class DimensionEditor : FilterPropertyEditorControl<ScorecardFilterWebPart>
{
	private sealed class InternalEditor : StringSelectPropertyEditor<ScorecardFilterWebPart>
	{
		private OdcFileNameEditor odcFileEditor;

		private Dimension selectedDimension;

		public Dimension SelectedDimension
		{
			get
			{
				if (selectedDimension == null)
				{
					CubeDef selectedCube = odcFileEditor.SelectedCube;
					if (selectedCube != null)
					{
						string value = Value;
						if (!string.IsNullOrEmpty(value))
						{
							selectedDimension = selectedCube.Dimensions.Find(value);
						}
					}
				}
				return selectedDimension;
			}
		}

		public event EventHandler DimensionChanged;

		public InternalEditor(OdcFileNameEditor odcFileEditor)
			: base("AS_dimension", required: true)
		{
			this.odcFileEditor = odcFileEditor;
			OdcFileNameEditor odcFileNameEditor = this.odcFileEditor;
			EventHandler value = delegate
			{
				Repopulate();
				OnDimensionChanged();
			};
			odcFileNameEditor.CubeChanged += value;
		}

		protected override DropDownList CreateEditControl()
		{
			DropDownList dropDownList = base.CreateEditControl();
			dropDownList.AutoPostBack = true;
			dropDownList.SelectedIndexChanged += delegate
			{
				OnDimensionChanged();
			};
			return dropDownList;
		}

		protected override void ApplyChanges(ScorecardFilterWebPart webPart)
		{
			if (SelectedDimension != null)
			{
				webPart.DimensionName = SelectedDimension.Name;
			}
		}

		protected override void SyncChanges(ScorecardFilterWebPart webPart)
		{
			Value = webPart.DimensionName;
		}

		protected override void AddListItems()
		{
			CubeDef selectedCube = odcFileEditor.SelectedCube;
			if (selectedCube != null)
			{
				ListItemCollection items = base.List.Items;
				items.Add(new ListItem());
				DimensionCollection.Enumerator enumerator = selectedCube.Dimensions.GetEnumerator();
				while (enumerator.MoveNext())
				{
					Dimension current = enumerator.Current;
					items.Add(new ListItem(current.Caption, current.Name));
				}
			}
		}

		private void OnDimensionChanged()
		{
			selectedDimension = null;
			if (this.DimensionChanged != null)
			{
				this.DimensionChanged(this, EventArgs.Empty);
			}
		}
	}

	public Dimension SelectedDimension => Editor.SelectedDimension;

	private new InternalEditor Editor => (InternalEditor)base.Editor;

	public event EventHandler DimensionChanged
	{
		add
		{
			Editor.DimensionChanged += value;
		}
		remove
		{
			Editor.DimensionChanged -= value;
		}
	}

	public DimensionEditor(OdcFileNameEditor odcFileEditor)
		: base(WCUtil.Text(htmlEncode: false, LocStringId.Filters_Dimension), (ComposedPropertyEditor<ScorecardFilterWebPart>)new InternalEditor(odcFileEditor))
	{
		base.DisableWhenConnected = true;
	}
}
