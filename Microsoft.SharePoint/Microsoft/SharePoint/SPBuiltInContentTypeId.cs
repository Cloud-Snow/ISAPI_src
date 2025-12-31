using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>A class that retrieves <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> objects that represent identifiers (IDs) for built-in content types.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPBuiltInContentTypeId
{
	/// <summary>Contains the content identifier (ID) for the System content type.</summary>
	public static readonly SPContentTypeId System = new SPContentTypeId("0x");

	/// <summary>Contains the content identifier (ID) for the Item content type.</summary>
	public static readonly SPContentTypeId Item = new SPContentTypeId("0x01");

	/// <summary>Contains the content identifier (ID) for the Document content type.</summary>
	public static readonly SPContentTypeId Document = new SPContentTypeId("0x0101");

	/// <summary>Contains the content identifier (ID) for the XMLDocument content type.</summary>
	public static readonly SPContentTypeId XMLDocument = new SPContentTypeId("0x010101");

	/// <summary>Contains the content identifier (ID) for the ODCDocument content type.</summary>
	public static readonly SPContentTypeId ODCDocument = new SPContentTypeId("0x010100629D00608F814dd6AC8A86903AEE72AA");

	/// <summary>Contains the content identifier (ID) for the UDCDocument content type.</summary>
	public static readonly SPContentTypeId UDCDocument = new SPContentTypeId("0x010100B4CBD48E029A4ad8B62CB0E41868F2B0");

	/// <summary>Contains the content identifier (ID) for the Picture content type.</summary>
	public static readonly SPContentTypeId Picture = new SPContentTypeId("0x010102");

	/// <summary>Contains the content identifier (ID) for the UntypedDocument content type.</summary>
	public static readonly SPContentTypeId UntypedDocument = new SPContentTypeId("0x010104");

	/// <summary>Contains the content identifier (ID) for the MasterPage content type.</summary>
	public static readonly SPContentTypeId MasterPage = new SPContentTypeId("0x010105");

	/// <summary>Contains the content identifier (ID) for the WikiDocument content type.</summary>
	public static readonly SPContentTypeId WikiDocument = new SPContentTypeId("0x010108");

	/// <summary>Contains the content identifier (ID) for the DocumentWorkflowItem content type.</summary>
	public static readonly SPContentTypeId DocumentWorkflowItem = new SPContentTypeId("0x010107");

	/// <summary>Contains the content identifier (ID) for the Event content type.</summary>
	public static readonly SPContentTypeId Event = new SPContentTypeId("0x0102");

	/// <summary>Contains the content identifier (ID) for the Issue content type.</summary>
	public static readonly SPContentTypeId Issue = new SPContentTypeId("0x0103");

	/// <summary>Contains the content identifier (ID) for the Announcement content type.</summary>
	public static readonly SPContentTypeId Announcement = new SPContentTypeId("0x0104");

	/// <summary>Contains the content identifier (ID) for the Link content type.</summary>
	public static readonly SPContentTypeId Link = new SPContentTypeId("0x0105");

	/// <summary>Contains the content identifier (ID) for the Contact content type.</summary>
	public static readonly SPContentTypeId Contact = new SPContentTypeId("0x0106");

	/// <summary>Contains the content identifier (ID) for the Message content type.</summary>
	public static readonly SPContentTypeId Message = new SPContentTypeId("0x0107");

	/// <summary>Contains the content identifier (ID) for the Discussion content type.</summary>
	public static readonly SPContentTypeId Discussion = new SPContentTypeId("0x012002");

	/// <summary>Contains the content identifier (ID) for the Task content type.</summary>
	public static readonly SPContentTypeId Task = new SPContentTypeId("0x0108");

	/// <summary>Contains the content identifier (ID) for the WorkflowTask content type.</summary>
	public static readonly SPContentTypeId WorkflowTask = new SPContentTypeId("0x010801");

	/// <summary>Contains the content identifier (ID) for the AdminTask content type.</summary>
	public static readonly SPContentTypeId AdminTask = new SPContentTypeId("0x010802");

	/// <summary>Contains the content identifier (ID) for the WorkflowHistory content type.</summary>
	public static readonly SPContentTypeId WorkflowHistory = new SPContentTypeId("0x0109");

	/// <summary>Contains the content identifier (ID) for the BlogPost content type.</summary>
	public static readonly SPContentTypeId BlogPost = new SPContentTypeId("0x0110");

	/// <summary>Contains the content identifier (ID) for the BlogComment content type.</summary>
	public static readonly SPContentTypeId BlogComment = new SPContentTypeId("0x0111");

	/// <summary>Contains the content identifier (ID) for the Folder content type.</summary>
	public static readonly SPContentTypeId Folder = new SPContentTypeId("0x0120");

	/// <summary>Contains the content identifier (ID) for the RootOfList content type.</summary>
	public static readonly SPContentTypeId RootOfList = new SPContentTypeId("0x012001");

	/// <summary>Contains the content identifier (ID) for the Person content type.</summary>
	public static readonly SPContentTypeId Person = new SPContentTypeId("0x010A");

	/// <summary>Contains the content identifier (ID) for the SharePoint content type.</summary>
	public static readonly SPContentTypeId SharePointGroup = new SPContentTypeId("0x010B");

	/// <summary>Contains the content identifier (ID) for the DomainGroup content type.</summary>
	public static readonly SPContentTypeId DomainGroup = new SPContentTypeId("0x010C");

	/// <summary>Contains the content identifier (ID) for the BasicPage content type.</summary>
	public static readonly SPContentTypeId BasicPage = new SPContentTypeId("0x010109");

	/// <summary>Contains the content identifier (ID) for the WebPartPage content type.</summary>
	public static readonly SPContentTypeId WebPartPage = new SPContentTypeId("0x01010901");

	/// <summary>Contains the content identifier (ID) for the LinkToDocument content type.</summary>
	public static readonly SPContentTypeId LinkToDocument = new SPContentTypeId("0x01010A");

	/// <summary>Contains the content identifier (ID) for the FarEastContact content type.</summary>
	public static readonly SPContentTypeId FarEastContact = new SPContentTypeId("0x0116");

	/// <summary>Contains the content identifier (ID) for the DublinCoreName content type.</summary>
	public static readonly SPContentTypeId DublinCoreName = new SPContentTypeId("0x01010B");

	public static readonly SPContentTypeId HealthRuleDefinition = new SPContentTypeId("0x01003A8AA7A4F53046158C5ABD98036A01D5");

	public static readonly SPContentTypeId HealthReport = new SPContentTypeId("0x0100F95DB3A97E8046b58C6A54FB31F2BD46");

	public static readonly SPContentTypeId SummaryTask = new SPContentTypeId("0x012004");

	public static readonly SPContentTypeId DocumentSet = new SPContentTypeId("0x0120d5");

	public static readonly SPContentTypeId Schedule = new SPContentTypeId("0x0102007dbdc1392eaf4ebbbf99e41d8922b264");

	public static readonly SPContentTypeId ResourceReservation = new SPContentTypeId("0x0102004f51efdea49c49668ef9c6744c8cf87d");

	public static readonly SPContentTypeId ScheduleAndResourceReservation = new SPContentTypeId("0x01020072bb2a38f0db49c3a96cf4fa85529956");

	public static readonly SPContentTypeId GbwCirculationCTName = new SPContentTypeId("0x01000f389e14c9ce4ce486270b9d4713a5d6");

	public static readonly SPContentTypeId GbwOfficialNoticeCTName = new SPContentTypeId("0x01007ce30dd1206047728bafd1c39a850120");

	public static readonly SPContentTypeId CallTracking = new SPContentTypeId("0x0100807fbac5eb8a4653b8d24775195b5463");

	public static readonly SPContentTypeId Resource = new SPContentTypeId("0x01004c9f4486fbf54864a7b0a33d02ad19b1");

	public static readonly SPContentTypeId ResourceGroup = new SPContentTypeId("0x0100ca13f2f8d61541b180952dfb25e3e8e4");

	public static readonly SPContentTypeId Holiday = new SPContentTypeId("0x01009be2ab5291bf4c1a986910bd278e4f18");

	public static readonly SPContentTypeId Timecard = new SPContentTypeId("0x0100c30dda8edb2e434ea22d793d9ee42058");

	public static readonly SPContentTypeId WhatsNew = new SPContentTypeId("0x0100a2ca87ff01b442ad93f37cd7dd0943eb");

	public static readonly SPContentTypeId Whereabouts = new SPContentTypeId("0x0100fbeee6f0c500489b99cda6bb16c398f7");

	public static readonly SPContentTypeId IMEDictionaryItem = new SPContentTypeId("0x010018f21907ed4e401cb4f14422abc65304");

	public static readonly SPContentTypeId XSLStyle = new SPContentTypeId("0x010100734778F2B7DF462491FC91844AE431CF");

	public static readonly SPContentTypeId MasterPagePreview = new SPContentTypeId("0x010106");

	public static readonly SPContentTypeId DisplayTemplateJS = new SPContentTypeId("0x0101002039C03B61C64EC4A04F5361F3851068");

	private static Dictionary<SPContentTypeId, bool> s_dict = null;

	private SPBuiltInContentTypeId()
	{
	}

	/// <summary>Determines whether a specified content type identifier (ID) belongs to a built-in content type.</summary>
	/// <returns>true if the content type ID applies to a built-in content type; otherwise false.</returns>
	/// <param name="contentTypeId">An <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> object.</param>
	public static bool Contains(SPContentTypeId contentTypeId)
	{
		if (s_dict == null)
		{
			s_dict = new Dictionary<SPContentTypeId, bool>(54);
			s_dict[Whereabouts] = true;
			s_dict[UDCDocument] = true;
			s_dict[Item] = true;
			s_dict[Issue] = true;
			s_dict[WikiDocument] = true;
			s_dict[GbwCirculationCTName] = true;
			s_dict[HealthRuleDefinition] = true;
			s_dict[Announcement] = true;
			s_dict[SummaryTask] = true;
			s_dict[DublinCoreName] = true;
			s_dict[XSLStyle] = true;
			s_dict[ResourceGroup] = true;
			s_dict[AdminTask] = true;
			s_dict[Schedule] = true;
			s_dict[Discussion] = true;
			s_dict[ScheduleAndResourceReservation] = true;
			s_dict[DocumentWorkflowItem] = true;
			s_dict[MasterPagePreview] = true;
			s_dict[Document] = true;
			s_dict[BlogComment] = true;
			s_dict[Resource] = true;
			s_dict[HealthReport] = true;
			s_dict[DomainGroup] = true;
			s_dict[XMLDocument] = true;
			s_dict[Event] = true;
			s_dict[DocumentSet] = true;
			s_dict[WorkflowHistory] = true;
			s_dict[GbwOfficialNoticeCTName] = true;
			s_dict[ODCDocument] = true;
			s_dict[Message] = true;
			s_dict[ResourceReservation] = true;
			s_dict[WhatsNew] = true;
			s_dict[DisplayTemplateJS] = true;
			s_dict[Person] = true;
			s_dict[IMEDictionaryItem] = true;
			s_dict[MasterPage] = true;
			s_dict[CallTracking] = true;
			s_dict[SharePointGroup] = true;
			s_dict[Folder] = true;
			s_dict[Timecard] = true;
			s_dict[BlogPost] = true;
			s_dict[System] = true;
			s_dict[Picture] = true;
			s_dict[RootOfList] = true;
			s_dict[WebPartPage] = true;
			s_dict[Link] = true;
			s_dict[Task] = true;
			s_dict[UntypedDocument] = true;
			s_dict[Holiday] = true;
			s_dict[Contact] = true;
			s_dict[FarEastContact] = true;
			s_dict[BasicPage] = true;
			s_dict[WorkflowTask] = true;
			s_dict[LinkToDocument] = true;
		}
		bool value = false;
		s_dict.TryGetValue(contentTypeId, out value);
		return value;
	}
}
