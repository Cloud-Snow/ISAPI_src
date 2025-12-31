using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies a field type for a field.</summary>
[ClientCallableType(Name = "FieldType", ServerTypeId = "{5760D11E-6E91-4eb1-AEF5-272502AEDF52}")]
[SubsetCallableType]
public enum SPFieldType
{
	/// <summary>Not used. Value = 0.</summary>
	Invalid,
	/// <summary>Specifies positive or negative integer values. Corresponds to the Integer field type that is specified on the Field element. Value = 1.</summary>
	Integer,
	/// <summary>Specifies a single line of text. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldText" /> class and to the Text field type that is specified on the Field element. Value = 2.</summary>
	Text,
	/// <summary>Specifies a field that can contain multiple lines of text. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldMultiLineText" /> class and to the Note field type that is specified on the Field element. Value = 3.</summary>
	Note,
	/// <summary>Specifies date and time values. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldDateTime" /> class and to the DateTime field type that is specified on the Field element. Value = 4.</summary>
	DateTime,
	/// <summary>Specifies an integer used for internal ID fields. Corresponds to the Counter field type that is specified on the Field element. Value = 5.</summary>
	Counter,
	/// <summary>Specifies a predetermined set of values that can be used to enter data into the field. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldChoice" /> class and to the Choice field type that is specified on the Field element. Value = 6.</summary>
	Choice,
	/// <summary>Specifies references to values in other lists. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldLookup" /> class and to the Lookup field type that is specified on the Field element. Value = 7.</summary>
	Lookup,
	/// <summary>Specifies Boolean values that are stored in the database as 1 or 0. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldBoolean" /> class and to the Boolean field type that is specified on the Field element. Value = 8.</summary>
	Boolean,
	/// <summary>Specifies floating point numbers. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldNumber" /> class and to the Number field type that is specified on the Field element. Value = 9.</summary>
	Number,
	/// <summary>Specifies currency values formatted based on a specific locale. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldCurrency" /> class and to the Currency field type that is specified on the Field element. Value = 10.</summary>
	Currency,
	/// <summary>Specifies hyperlinks. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldUrl" /> class and to the URL field type that is specified on the Field element. Value = 11.</summary>
	URL,
	/// <summary>Specifies an abstract field type that depends on other fields for its content and definition. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldComputed" /> class and to the Computed field type that is specified on the Field element. Value = 12.</summary>
	Computed,
	/// <summary>Specifies a field that is used in the creation and display of threaded Web discussions. Corresponds to the Threading field type that is specified on the Field element. Value = 13.</summary>
	Threading,
	/// <summary>Specifies GUIDs. Corresponds to the Guid field type that is specified on the Field element. Value = 14.</summary>
	Guid,
	/// <summary>Specifies multiple values per list item. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldMultiChoice" /> class and to the MultiChoice field type that is specified on the Field element. Value = 15.</summary>
	MultiChoice,
	/// <summary>Specifies a Choice field for a data sheet. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldRatingScale" /> class and to the GridChoice field type that is specified on the Field element. Value = 16.</summary>
	GridChoice,
	/// <summary>Specifies calculated values. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldCalculated" /> class and to the Calculated field type that is specified on the Field element. Value = 17.</summary>
	Calculated,
	/// <summary>Specifies files. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldFile" /> class and to the File field type that is specified on the Field element. Value = 18.</summary>
	File,
	/// <summary>Specifies attachments. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldAttachments" /> class and to the Attachments field type that is specified on the Field element. Value = 19.</summary>
	Attachments,
	/// <summary>Specifies users of a SharePoint site. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldUser" /> class and to the User field type that is specified on the Field element. Value = 20.</summary>
	User,
	/// <summary>Specifies a field that is used in calendars for recurring events and abstract field type that, like computed fields, depends on other fields for its content and definition. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldRecurrence" /> class and to the Recurrence field type that is specified on the Field element. Value = 21.</summary>
	Recurrence,
	/// <summary>Specifies a link between projects in a Meetings Workspace site. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldCrossProjectLink" /> class and to the CrossProjectLink field type that is specified on the Field element. Value = 22.</summary>
	CrossProjectLink,
	/// <summary>Specifies Content Approval status. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldModStat" /> class and to the ModStat field type that is specified on the Field element. Value = 23.</summary>
	ModStat,
	/// <summary>Specifies errors. Value = 24.</summary>
	Error,
	/// <summary>Specifies a content type ID. Corresponds to the ContentTypeId field type that is specified on the Field element. Value = 25.</summary>
	ContentTypeId,
	/// <summary>Inserts a page break in a survey list. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldPageSeparator" /> class and to the PageSeparator field type that is specified on the Field element. Value = 26.</summary>
	PageSeparator,
	/// <summary>Specifies the ID that indicates the relative position of a message within a conversation thread. Corresponds to the ThreadIndex field type that is specified on the Field element. Value = 27.</summary>
	ThreadIndex,
	/// <summary>Specifies workflow status. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldWorkflowStatus" /> class and to the WorkflowStatus field type that is specified on the Field element. Value = 28.</summary>
	WorkflowStatus,
	/// <summary>Specifies an all day event. Corresponds to the <see cref="T:Microsoft.SharePoint.SPFieldAllDayEvent" /> class and to the AllDayEvent field type that is specified on the Field element. Value = 29.</summary>
	AllDayEvent,
	/// <summary>Specifies a workflow event type. Corresponds to the WorkflowEventType field type that is specified on the Field element. Value = 30.</summary>
	WorkflowEventType,
	Geolocation,
	OutcomeChoice,
	/// <summary>Specifies the maximum number of items. Value = 31.</summary>
	MaxItems
}
