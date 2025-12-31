using System;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Contains information about an audited event that is connected to a site collection, site, folder, list, or list item. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPAuditEntry
{
	private Guid m_guidSiteId;

	private Guid m_guidItemId;

	private SPAuditItemType m_itemType;

	private int m_userId;

	private int? m_appPrincipalId;

	private string m_strMachineName;

	private string m_strMachineIP;

	private string m_strDocLocation;

	private SPAuditLocationType m_locationType;

	private DateTime m_dtOccurred;

	private SPAuditEventType m_event;

	private string m_strEventName;

	private SPAuditEventSource m_eventSource;

	private string m_strSourceName;

	private string m_strEventData;

	/// <summary>Gets the Windows SharePoint Services 3.0 GUID of the site collection. </summary>
	/// <returns>A <see cref="T:System.Guid" /> that identifies the site collection that hosts the audited object. </returns>
	public Guid SiteId => m_guidSiteId;

	/// <summary>Gets the Windows SharePoint Services 3.0 GUID of the audited object. </summary>
	/// <returns>A <see cref="T:System.Guid" /> that identifies the object whose event is represented by the <see cref="T:Microsoft.SharePoint.SPAuditEntry" />. </returns>
	public Guid ItemId => m_guidItemId;

	/// <summary>Gets the type of object whose event is represented by the <see cref="T:Microsoft.SharePoint.SPAuditEntry" />. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAuditItemType" /> that identifies the type of the audited object.</returns>
	public SPAuditItemType ItemType => m_itemType;

	/// <summary>Gets the ID of the user who caused the event. </summary>
	/// <returns>An <see cref="T:System.Int32" /> that represents the user's ID from the SharePoint user's database.</returns>
	public int UserId => m_userId;

	public int? AppPrincipalId => m_appPrincipalId;

	/// <summary>Gets the name of the computer that initiated the event. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the computer's name. </returns>
	public string MachineName => m_strMachineName;

	/// <summary>Gets the IP address of the computer that initiated the event. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the computer's IP address. </returns>
	public string MachineIP => m_strMachineIP;

	/// <summary>Gets the location of an audited object at the time of the audited event. </summary>
	/// <returns>A <see cref="T:System.String" /> representing the location of the object being audited.</returns>
	public string DocLocation => m_strDocLocation;

	/// <summary>Gets a value that indicates where the event occurred.</summary>
	/// <returns>In Windows SharePoint Services 3.0, this property always returns <see cref="F:Microsoft.SharePoint.SPAuditLocationType.Url" /> or <see cref="F:Microsoft.SharePoint.SPAuditLocationType.Invalid" />.</returns>
	public SPAuditLocationType LocationType => m_locationType;

	/// <summary>Gets the date and time of the audited event expressed in Coordinated Universal Time (UTC). </summary>
	/// <returns>A <see cref="T:System.DateTime" /> that represents the moment, in UTC time, at which the event occurred. </returns>
	public DateTime Occurred => m_dtOccurred;

	/// <summary>Gets a value that identifies the type of event. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPAuditEventType" /> that represents the type of event.</returns>
	public SPAuditEventType Event => m_event;

	/// <summary>Gets the name of the type of a custom audited event. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the type of custom event. </returns>
	public string EventName => m_strEventName;

	/// <summary>A value that indicates whether the event occurred as a result of user action in the Windows SharePoint Services 3.0 user interface (UI) or programmatically. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAuditEventSource" /> value that specifies whether the event was caused by code that uses the Windows SharePoint Services 3.0 object model (specifically, one of the <see cref="Overload:Microsoft.SharePoint.SPAudit.WriteAuditEvent" /> methods) or by a user through the UI of the Windows SharePoint Services 3.0 deployment. </returns>
	public SPAuditEventSource EventSource => m_eventSource;

	/// <summary>Gets the name of the application that caused the event and wrote the <see cref="T:Microsoft.SharePoint.SPAuditEntry" /> data to the SharePoint database. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the application that called <see cref="Overload:Microsoft.SharePoint.SPAudit.WriteAuditEvent" />. An example is "My SharePoint Solution". </returns>
	public string SourceName => m_strSourceName;

	/// <summary>Gets data, in XML markup, that is specific to the type of event identified in the <see cref="P:Microsoft.SharePoint.SPAuditEntry.Event" /> property. </summary>
	/// <returns>A <see cref="T:System.String" /> that holds XML markup providing data that is specific to the type of event that the <see cref="T:Microsoft.SharePoint.SPAuditEntry" /> object represents. </returns>
	public string EventData => m_strEventData;

	internal SPAuditEntry(Guid siteId, Guid itemId, SPAuditItemType itemType, int userId, string machineName, string machineIP, string docLocation, SPAuditLocationType locationType, DateTime occurred, SPAuditEventType eventType, string eventName, SPAuditEventSource eventSource, string sourceName, string eventData, int? appPrincipalId)
	{
		m_guidSiteId = siteId;
		m_guidItemId = itemId;
		m_itemType = itemType;
		m_userId = userId;
		m_appPrincipalId = appPrincipalId;
		m_strMachineName = machineName;
		m_strMachineIP = machineIP;
		m_strDocLocation = docLocation;
		m_locationType = locationType;
		m_dtOccurred = occurred;
		m_event = eventType;
		m_strEventName = eventName;
		m_eventSource = eventSource;
		m_strSourceName = sourceName;
		m_strEventData = eventData;
	}

	/// <summary>Gets the values of all of the <see cref="T:Microsoft.SharePoint.SPAuditEntry" /> properties as XML markup. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents all the data for the audit entry in XML. </returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		StringBuilder stringBuilder = new StringBuilder("<AuditEntry>");
		stringBuilder.AppendFormat("<SiteId>{0}</SiteId><ItemId>{1}</ItemId><ItemType>{2}</ItemType>", SiteId, ItemId, ItemType);
		if (UserId >= 0)
		{
			stringBuilder.AppendFormat("<UserId>{0}</UserId>", UserId);
		}
		if (MachineName != null)
		{
			stringBuilder.AppendFormat("<MachineName>{0}</MachineName>", MachineName);
		}
		if (MachineIP != null)
		{
			stringBuilder.AppendFormat("<MachineIP>{0}</MachineIP>", MachineIP);
		}
		if (DocLocation != null)
		{
			stringBuilder.AppendFormat("<DocLocation>{0}</DocLocation>", DocLocation);
		}
		if (LocationType != SPAuditLocationType.Invalid)
		{
			stringBuilder.AppendFormat("<LocationType>{0}</LocationType>", LocationType);
		}
		stringBuilder.AppendFormat("<Occurred>{0}</Occurred><Event>{1}</Event>", Occurred, Event);
		if (EventName != null)
		{
			stringBuilder.AppendFormat("<EventName>{0}</EventName>", EventName);
		}
		stringBuilder.AppendFormat("<EventSource>{0}</EventSource>", EventSource);
		if (SourceName != null)
		{
			stringBuilder.AppendFormat("<SourceName>{0}</SourceName>", SourceName);
		}
		if (EventData != null)
		{
			stringBuilder.AppendFormat("<EventData>{0}</EventData>", EventData);
		}
		if (AppPrincipalId.HasValue)
		{
			stringBuilder.AppendFormat("<AppPrincipalId>{0}</AppPrincipalId>", AppPrincipalId.Value);
		}
		stringBuilder.Append("</AuditEntry>");
		return stringBuilder.ToString();
	}
}
