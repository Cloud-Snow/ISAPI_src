using System;
using System.Globalization;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

public abstract class BaseRequiredDescendantOfValidator : ActivityValidator
{
	protected abstract Type[] PossibleAncestorTypes();

	public override ValidationErrorCollection Validate(ValidationManager manager, object obj)
	{
		ValidationErrorCollection validationErrorCollection = base.Validate(manager, obj);
		if (!(obj is Activity activity))
		{
			string format = SR.GetString(SR.Ids.ValidatorInvalidForCallingType, CultureInfo.CurrentUICulture);
			string message = string.Format(CultureInfo.InvariantCulture, format, new object[2]
			{
				GetType().FullName,
				typeof(Activity).FullName
			});
			throw new ArgumentException(message);
		}
		Activity activity2 = activity;
		Type[] array = PossibleAncestorTypes();
		while (activity2 != null)
		{
			Type type = activity2.GetType();
			Type[] array2 = array;
			foreach (Type type2 in array2)
			{
				if (type2.IsAssignableFrom(type))
				{
					return validationErrorCollection;
				}
			}
			activity2 = activity2.Parent;
		}
		string format2 = SR.GetString(SR.Ids.ValidatorMissingRequiredAncestorError, CultureInfo.CurrentUICulture);
		string text = string.Empty;
		Type[] array3 = array;
		foreach (Type type3 in array3)
		{
			if (!string.IsNullOrEmpty(text))
			{
				text += ",";
			}
			text += type3.FullName;
		}
		string errorText = string.Format(CultureInfo.InvariantCulture, format2, new object[2]
		{
			activity.GetType().FullName,
			text
		});
		validationErrorCollection.Add(new ValidationError(errorText, 16));
		return validationErrorCollection;
	}
}
