using System;
using System.Collections.Generic;
using System.Globalization;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.Office.Workflow.Actions;

public sealed class OfficeTaskValidator : CompositeActivityValidator
{
	public override ValidationErrorCollection Validate(ValidationManager manager, object obj)
	{
		ValidationErrorCollection validationErrorCollection = base.Validate(manager, obj);
		if (!(obj is OfficeTask officeTask))
		{
			string format = SR.GetString(SR.Ids.ValidatorInvalidForCallingType, CultureInfo.CurrentUICulture);
			string message = string.Format(CultureInfo.CurrentCulture, format, new object[2]
			{
				GetType().FullName,
				typeof(OfficeTask).FullName
			});
			throw new ArgumentException(message);
		}
		Dictionary<Type, int> dictionary = new Dictionary<Type, int>();
		dictionary.Add(typeof(OnTaskProcessStarted), 0);
		dictionary.Add(typeof(OnTaskAssigning), 0);
		dictionary.Add(typeof(OnTaskCompleted), 0);
		dictionary.Add(typeof(CheckExitConditions), 0);
		dictionary.Add(typeof(OnTaskProcessCompleted), 0);
		dictionary.Add(typeof(OnTaskProcessCanceled), 0);
		dictionary.Add(typeof(OnTaskPending), 0);
		dictionary.Add(typeof(OnTaskProcessPending), 0);
		dictionary.Add(typeof(OnTaskExpired), 0);
		dictionary.Add(typeof(OnTaskDeleted), 0);
		foreach (Activity activity in officeTask.Activities)
		{
			Type type = activity.GetType();
			bool flag = false;
			if (typeof(CancellationHandlerActivity).IsAssignableFrom(type))
			{
				flag = true;
			}
			if (typeof(FaultHandlersActivity).IsAssignableFrom(type))
			{
				flag = true;
			}
			foreach (Type key in dictionary.Keys)
			{
				if (key.IsAssignableFrom(type))
				{
					dictionary[key]++;
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				string format2 = SR.GetString(SR.Ids.ValidatorInvalidDirectChild, CultureInfo.CurrentUICulture);
				string errorText = string.Format(CultureInfo.CurrentCulture, format2, new object[2]
				{
					type.FullName,
					typeof(OfficeTask).FullName
				});
				validationErrorCollection.Add(new ValidationError(errorText, 15));
			}
		}
		foreach (Type key2 in dictionary.Keys)
		{
			CheckQuantityForErrors(validationErrorCollection, key2, dictionary[key2]);
		}
		return validationErrorCollection;
	}

	private static void CheckQuantityForErrors(ValidationErrorCollection validationErrors, Type concerntedType, int countofType)
	{
		if (countofType > 1)
		{
			string format = SR.GetString(SR.Ids.ValidatorMultipleChildrenOfTypeError, CultureInfo.CurrentUICulture);
			string errorText = string.Format(CultureInfo.CurrentCulture, format, new object[2]
			{
				concerntedType.FullName,
				typeof(OfficeTask).FullName
			});
			validationErrors.Add(new ValidationError(errorText, 21));
		}
	}
}
