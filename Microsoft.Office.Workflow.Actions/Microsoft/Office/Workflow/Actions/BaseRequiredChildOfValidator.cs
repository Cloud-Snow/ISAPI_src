using System;
using System.Globalization;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

public abstract class BaseRequiredChildOfValidator : CompositeActivityValidator
{
	protected abstract Type RequiredParentType { get; }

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
		Activity parent = activity.Parent;
		if (parent != null)
		{
			Type type = parent.GetType();
			if (RequiredParentType.IsAssignableFrom(type))
			{
				return validationErrorCollection;
			}
		}
		string format2 = SR.GetString(SR.Ids.ValidatorMissingRequiredParentError, CultureInfo.CurrentUICulture);
		string errorText = string.Format(CultureInfo.InvariantCulture, format2, new object[2]
		{
			activity.GetType().FullName,
			RequiredParentType.FullName
		});
		validationErrorCollection.Add(new ValidationError(errorText, 16));
		return validationErrorCollection;
	}
}
