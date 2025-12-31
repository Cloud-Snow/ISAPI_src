namespace Microsoft.SharePoint.WorkManagement.Client;

public enum WriteFieldErrorType
{
	NoValue,
	TaskNotFound,
	InvalidInput,
	TaskDeleted,
	FieldConflict,
	Validation,
	LocationInvalid,
	Unknown,
	DueDateInvalid,
	StartDateInvalid,
	DescriptionInvalid,
	IsCompletedInvalid,
	TitleInvalid,
	EditUrlInvalid,
	AccessDenied,
	PromoteTargetTaskNotPersonal,
	PromotionFailedInProvider
}
