using System;
using System.ComponentModel;
using System.Globalization;

namespace Microsoft.Office.Workflow.Actions;

[AttributeUsage(AttributeTargets.All)]
internal sealed class SRCategoryAttribute : CategoryAttribute
{
	private SR.Ids descriptionValue;

	public SRCategoryAttribute(SR.Ids description)
		: base(SR.GetString(description, CultureInfo.CurrentUICulture))
	{
		descriptionValue = description;
	}

	protected override string GetLocalizedString(string value)
	{
		return SR.GetString(descriptionValue, CultureInfo.CurrentUICulture);
	}
}
