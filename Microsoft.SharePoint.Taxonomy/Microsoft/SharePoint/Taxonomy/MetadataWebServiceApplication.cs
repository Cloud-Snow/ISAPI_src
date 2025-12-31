using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Security.Principal;
using System.ServiceModel;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.AccessControl;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy.ContentTypeSync;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.Web.Constraint;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Taxonomy;

[Guid("E9E9EF85-DFD9-4a5b-8206-48B2352CED9D")]
[MetadataWebServiceApplicationBackupBehavior]
[ServiceBehavior(InstanceContextMode = InstanceContextMode.PerSession, ConcurrencyMode = ConcurrencyMode.Multiple, IncludeExceptionDetailInFaults = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[WebServiceConstraint(Type = ConstraintType.Schema, Value = "<xs:schema \r\n        xmlns:xs='http://www.w3.org/2001/XMLSchema' \r\n        xmlns:ser='http://schemas.microsoft.com/2003/10/Serialization/' \r\n        xmlns:mst='http://schemas.datacontract.org/2004/07/Microsoft.SharePoint.Taxonomy' \r\n        xmlns:mstc='http://schemas.datacontract.org/2004/07/Microsoft.SharePoint.Taxonomy.ContentTypeSync' \r\n        targetNamespace='http://schemas.microsoft.com/sharepoint/taxonomy/soap/' >\r\n  \r\n  <xs:simpleType name='GroupType'>\r\n    <xs:restriction base='xs:int'>\r\n      <xs:enumeration value='0'/>\r\n      <!-- RegularGroup -->\r\n      <xs:enumeration value='1'/>\r\n      <!-- SystemGroup -->\r\n      <xs:enumeration value='2'/>\r\n      <!-- SiteCollectionGroup -->\r\n    </xs:restriction>\r\n  </xs:simpleType>\r\n\r\n  <xs:simpleType name='TermSetType'>\r\n    <xs:restriction base='xs:int'>\r\n      <xs:enumeration value='0'/>\r\n      <!-- Regular -->\r\n      <xs:enumeration value='1'/>\r\n      <!-- Keyword -->\r\n      <xs:enumeration value='2'/>\r\n      <!-- Orphaned -->\r\n    </xs:restriction>\r\n  </xs:simpleType>\r\n\r\n  <xs:simpleType name='CommandAction'>\r\n    <xs:restriction base='xs:int'>\r\n      <xs:enumeration value='0'/>\r\n      <!-- Add -->\r\n      <xs:enumeration value='1'/>\r\n      <!-- Edit -->\r\n      <xs:enumeration value='2'/>\r\n      <!-- Delete -->\r\n      <xs:enumeration value='3'/>\r\n      <!-- Move -->\r\n      <xs:enumeration value='4'/>\r\n      <!-- Copy -->\r\n      <xs:enumeration value='5'/>\r\n      <!-- Merge -->\r\n    </xs:restriction>\r\n  </xs:simpleType>\r\n\r\n  <xs:simpleType name='CommandActionBasic'>\r\n    <xs:restriction base='CommandAction'>\r\n      <xs:enumeration value='0'/>\r\n      <!-- Add -->\r\n      <xs:enumeration value='1'/>\r\n      <!-- Edit -->\r\n      <xs:enumeration value='2'/>\r\n      <!-- Delete -->\r\n    </xs:restriction>\r\n  </xs:simpleType>\r\n\r\n  <xs:simpleType name='InternalIdentifier'>\r\n    <xs:restriction base='xs:int'/>\r\n  </xs:simpleType>\r\n\r\n  <xs:simpleType name='LCID'>\r\n    <xs:restriction base='xs:int'/>\r\n  </xs:simpleType>\r\n\r\n  <xs:simpleType name='Rights'>\r\n    <xs:restriction base='xs:unsignedLong'>\r\n      <xs:minInclusive value='0' />\r\n      <xs:maxInclusive value='273' />\r\n    </xs:restriction>\r\n  </xs:simpleType>\r\n\r\n  <xs:simpleType name='ContentTypeId'>\r\n    <xs:restriction base='xs:string'>\r\n      <xs:pattern value='0x([0-9A-Fa-f][1-9A-Fa-f]|[1-9A-Fa-f][0-9A-Fa-f]|00[0-9A-Fa-f]{32})*' />\r\n      <xs:minLength value='2' />\r\n      <xs:maxLength value='1026' />\r\n    </xs:restriction>\r\n  </xs:simpleType>\r\n\r\n  <!-- GetApplicationLog(Guid partitionId) -->\r\n  <xs:complexType name='GetApplicationLogRoot'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element name='AL'>\r\n              <xs:complexType>\r\n                <xs:attribute name='a63' type='xs:string' use='required' />\r\n                <xs:attribute name='a64' type='xs:string' use='optional' />\r\n                <xs:attribute name='a65' type='mstc:SyndicationStatus' use='required' />\r\n                <xs:attribute name='a66' type='xs:string' use='required' />\r\n                <xs:attribute name='a7' type='xs:dateTime' use='required' />\r\n              </xs:complexType>\r\n            </xs:element>\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- GetUpdatedPackagesInformation(Guid partitionId, DateTime lastUpdateTime) -->\r\n  <xs:complexType name='GetUpdateInformationRoot'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element name='P' minOccurs='0' maxOccurs='unbounded'>\r\n              <xs:complexType>\r\n                <xs:attribute name='PId' type='ContentTypeId' use='required' />\r\n                <xs:attribute name='PType' type='ser:guid' use='required' />\r\n                <xs:attribute name='PP' type='xs:boolean' use='required' />\r\n              </xs:complexType>\r\n            </xs:element>\r\n            <xs:element name='T' type='xs:dateTime' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <xs:complexType name='WritePartionIndicator'>\r\n    <xs:attribute name='Id' type='ser:guid' use='required' />\r\n  </xs:complexType>\r\n\r\n  <xs:complexType name='ServiceSettings'>\r\n    <xs:attribute name='HubUri' type='xs:string' use='required' />\r\n    <xs:attribute name='RptOn' type='xs:boolean' use='required' />\r\n    <xs:attribute name='TSId' type='ser:guid' use='required' />\r\n    <xs:attribute name='CacheSec' type='xs:int' use='optional' />\r\n    <xs:attribute name='MaxChan' type='xs:int' use='optional' />\r\n  </xs:complexType>\r\n  <xs:complexType name='ServiceSettingsSettingsXmlDoc'>\r\n    <xs:sequence>\r\n      <xs:element name='MetadataSettings' minOccurs='1' maxOccurs='1' type='ServiceSettings' />\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='SS' typeName='SerializedECMServiceSettingsTableRow' annoteRowText='ECMServiceSettings'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMServiceSettingsTableRow'>\r\n    <!-- This is a string attribute with an encoded XML document of the ServiceSettingsSettingsXml type, but\r\n    the XSD cannot use an encoded complex type as the attribute:\r\n    <xs: annotation attribName='a62' annoteText='Settings'  annoteType='AttribColumnName' annotation='' /><xs:attribute name='a62' type='ServiceSettingsSettingsXmlDoc' use='required' /> -->\r\n    <!-- <xs:annotation attribName='a62' annoteText='Settings'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a62' type='xs:string' use='required' />\r\n  </xs:complexType>\r\n\r\n  <!-- <xs:annotation elementName='SGId' typeName='SystemGroupIdIndicator' annoteResultText='proc_ECM_GetSessionData.ResultSet3'  annoteType='ElementResultSetIndicatorViewRow' annotation='1' /> -->\r\n  <xs:complexType name='SystemGroupIdIndicator' >\r\n    <!-- <xs:annotation attribName='a9' annoteText='UniqueId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a9' type='ser:guid' use='required' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='KTSId' typeName='KeywordTermSetIdIndicator' annoteResultText='proc_ECM_GetSessionData.ResultSet4'  annoteType='ElementResultSetIndicatorViewRow' annotation='1' /> -->\r\n  <xs:complexType name='KeywordTermSetIdIndicator' >\r\n    <!-- <xs:annotation attribName='a9' annoteText='UniqueId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a9' type='ser:guid' use='required' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='OTSId' typeName='OrphanedTermSetIdIndicator' annoteResultText='proc_ECM_GetSessionData.ResultSet5'  annoteType='ElementResultSetIndicatorViewRow' annotation='1' /> -->\r\n  <xs:complexType name='OrphanedTermSetIdIndicator' >\r\n    <!-- <xs:annotation attribName='a9' annoteText='UniqueId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a9' type='ser:guid' use='required' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='partition' typeName='NewPartitionIndicator' annoteText='partition'  annoteType='ElementResultSetIndicatorViewRow' annotation='1' /> -->\r\n  <xs:complexType name='NewPartitionIndicator' >\r\n    <!-- <xs:annotation attribName='new' annoteText='new'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='new' type='xs:boolean' use='required' />\r\n  </xs:complexType>\r\n\r\n  <!-- <xs:annotation elementName='L' typeName='SerializedECMLanguageTableRow' annoteRowText='ECMLanguage'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMLanguageTableRow'>\r\n    <!-- <xs:annotation attribName='a0' annoteText='PartitionId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a0' type='ser:guid' use='required' />\r\n    <!-- <xs:annotation attribName='a59' annoteText='WorkingLanguageId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a59' type='LCID' use='required' />\r\n    <!-- <xs:annotation attribName='a58' annoteText='IsDefaultLanguage'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a58' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a5' annoteText='Action'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a5' type='CommandActionBasic' use='optional' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='P' typeName='SerializedECMPermissionTableRow' annoteRowText='ECMPermission'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMPermissionTableRow'>\r\n    <!-- <xs:annotation attribName='a2' annoteText='PrincipalName'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a2' type='xs:string' use='required' />\r\n    <!-- <xs:annotation attribName='a3' annoteText='DisplayName'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a3' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a4' annoteText='Rights'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a4' type='Rights' use='optional' />\r\n    <!--  <xs:annotation attribName='a1' annoteText='GroupId' annoteType='AttribColumnName' annotation='1' /> (0 for term store permissions) -->\r\n    <xs:attribute name='a1' type='InternalIdentifier' use='optional' />\r\n    <!-- <xs:annotation attribName='a0' annoteText='PartitionId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a0' type='ser:guid' use='optional' />\r\n    <!-- <xs:annotation attribName='a5' annoteText='Action'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a5' type='CommandActionBasic' use='optional' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='G' typeName='SerializedECMGroupTableRow' annoteRowText='ECMGroup'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMGroupTableRow'>\r\n    <xs:sequence>\r\n      <!-- during Write these children will exist to create or modify group permissions -->\r\n      <xs:element minOccurs='0' maxOccurs='unbounded' name='P' type='SerializedECMPermissionTableRow' />\r\n    </xs:sequence>\r\n    <!-- <xs:annotation attribName='a6' annoteText='Id'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a6' type='InternalIdentifier' use='required' />\r\n    <!-- <xs:annotation attribName='a0' annoteText='PartitionId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a0' type='ser:guid' use='required' />\r\n    <!-- <xs:annotation attribName='a7' annoteText='CreatedTime'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a7' type='xs:dateTime' use='optional' />\r\n    <!-- <xs:annotation attribName='a8' annoteText='LastModifiedTime'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a8' type='xs:dateTime' use='optional' />\r\n    <!-- <xs:annotation attribName='a9' annoteText='UniqueId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a9' type='ser:guid' use='optional' />\r\n    <!-- <xs:annotation attribName='a12' annoteText='Name'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a12' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a11' annoteText='Description'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a11' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a15' annoteText='Type'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a15' type='GroupType' use='optional' />\r\n    <!-- <xs:annotation attribName='a5' annoteText='Action'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a5' type='CommandActionBasic' use='optional' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TS' typeName='SerializedECMTermSetTableRow' annoteRowText='ECMTermSet'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermSetTableRow'>\r\n    <!-- <xs:annotation attribName='a6' annoteText='Id'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a6' type='InternalIdentifier' use='required' />\r\n    <!-- <xs:annotation attribName='a0' annoteText='PartitionId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a0' type='ser:guid' use='required' />\r\n    <!-- <xs:annotation attribName='a7' annoteText='CreatedTime'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a7' type='xs:dateTime' use='optional' />\r\n    <!-- <xs:annotation attribName='a8' annoteText='LastModifiedTime'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a8' type='xs:dateTime' use='optional' />\r\n    <!-- <xs:annotation attribName='a9' annoteText='UniqueId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a9' type='ser:guid' use='optional' />\r\n    <!-- <xs:annotation attribName='a14' annoteText='Owner'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a14' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a12' annoteText='Name'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a12' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a11' annoteText='Description'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a11' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a15' annoteText='Type'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a15' type='TermSetType' use='optional' />\r\n    <!-- <xs:annotation attribName='a16' annoteText='IsOpen'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a16' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a17' annoteText='AvailableForTagging'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a17' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a18' annoteText='Stakeholders'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a18' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a68' annoteText='Contact'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a68' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a1' annoteText='GroupId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a1' type='InternalIdentifier' use='optional' />\r\n    <!-- <xs:annotation attribName='a67' annoteText='CustomSortOrder'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a67' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a10' annoteText='SourceId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a10' type='InternalIdentifier' use='optional' />\r\n    <!-- <xs:annotation attribName='a5' annoteText='Action'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a5' type='CommandAction' use='optional' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='T' typeName='SerializedECMTermTableRowForRead' annoteRowText='ECMTerm'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermTableRowForRead'>\r\n\r\n    <!-- These are shared for SerializedECMTermTableRowBase (inheritance did not work the first try) -->\r\n    <!-- <xs:annotation attribName='a6' annoteText='Id'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a6' type='InternalIdentifier' use='required' />\r\n    <!-- <xs:annotation attribName='a0' annoteText='PartitionId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a0' type='ser:guid' use='required' />\r\n    <!-- These CreatedTime attribute is specific to SerializedECMTermTableRowForRead not shared from SerializedECMTermTableRowBase -->\r\n    <!-- <xs:annotation attribName='a7' annoteText='CreatedTime'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a7' type='xs:dateTime' use='optional' />\r\n    <!-- <xs:annotation attribName='a8' annoteText='LastModifiedTime'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a8' type='xs:dateTime' use='optional' />\r\n    <!-- <xs:annotation attribName='a9' annoteText='UniqueId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a9' type='ser:guid' use='optional' />\r\n    <!-- <xs:annotation attribName='a14' annoteText='Owner'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a14' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a19' annoteText='LastUsedTime'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a19' type='xs:dateTime' use='optional' />\r\n    <!-- <xs:annotation attribName='a20' annoteText='UseCount'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a20' type='xs:int' use='optional' />\r\n    <!-- <xs:annotation attribName='a21' annoteText='IsDeprecated'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a21' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a22' annoteText='IsDeleted'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a22' type='xs:boolean' use='optional' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='T' typeName='SerializedECMTermTableRowForWrite' annoteRowText='ECMTerm'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermTableRowForWrite'>\r\n    <xs:sequence minOccurs='0'>\r\n      <xs:choice minOccurs='0' maxOccurs='unbounded'>\r\n        <!-- <xs:annotation elementName='TL' typeName='SerializedECMTermLabelTableRowForRead' annoteRowText='ECMTermLabel'  annoteType='ElementTableRow' annotation='1' /> -->\r\n        <xs:element name='TL' type='SerializedECMTermLabelTableRowForWrite' />\r\n        <!-- <xs:annotation elementName='TD' typeName='SerializedECMTermDescriptionTableRowForWrite' annoteRowText='ECMTermLabel'  annoteType='ElementTableRow' annotation='1' /> -->\r\n        <xs:element name='TD' type='SerializedECMTermDescriptionTableRowForWrite' />\r\n        <!-- <xs:annotation elementName='TP' typeName='SerializedECMTermPropertyTableRowForWrite' annoteRowText='ECMTermLabel'  annoteType='ElementTableRow' annotation='1' /> -->\r\n        <xs:element name='TP' type='SerializedECMTermPropertyTableRowForWrite' />\r\n        <!-- <xs:annotation elementName='TM' typeName='SerializedECMTermSetMembershipTableRowForWrite' annoteRowText='ECMTermLabel'  annoteType='ElementTableRow' annotation='1' /> -->\r\n        <xs:element name='TM' type='SerializedECMTermSetMembershipTableRowForWrite' />\r\n      </xs:choice>\r\n    </xs:sequence>\r\n\r\n\r\n    <!-- These are shared for SerializedECMTermTableRowBase (inheritance did not work the first try) -->\r\n    <!-- <xs:annotation attribName='a6' annoteText='Id'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a6' type='InternalIdentifier' use='required' />\r\n    <!-- <xs:annotation attribName='a0' annoteText='PartitionId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a0' type='ser:guid' use='required' />\r\n    <!-- <xs:annotation attribName='a8' annoteText='LastModifiedTime'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a8' type='xs:dateTime' use='optional' />\r\n    <!-- <xs:annotation attribName='a9' annoteText='UniqueId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a9' type='ser:guid' use='optional' />\r\n    <!-- <xs:annotation attribName='a14' annoteText='Owner'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a14' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a19' annoteText='LastUsedTime'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a19' type='xs:dateTime' use='optional' />\r\n    <!-- <xs:annotation attribName='a20' annoteText='UseCount'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a20' type='xs:int' use='optional' />\r\n    <!-- <xs:annotation attribName='a21' annoteText='IsDeprecated'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a21' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a22' annoteText='IsDeleted'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a22' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a17' annoteText='AvailableForTagging'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a17' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a67' annoteText='CustomSortOrder'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a67' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a24' annoteText='TermSetId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a24' type='InternalIdentifier' use='optional' />\r\n    <!-- <xs:annotation attribName='a25' annoteText='ParentTermId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a25' type='InternalIdentifier' use='optional' />\r\n    <!-- <xs:annotation attribName='a26' annoteText='IsSource'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a26' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a74' annoteText='PinSourceTermSetId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a74' type='InternalIdentifier' use='optional' />\r\n\r\n    <!-- These are specific to SerializedECMTermTableRowForWrite not shared from SerializedECMTermTableRowBase -->\r\n    <!-- <xs:annotation attribName='a27' annoteText='AnyDefaultLabelChanged'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a27' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a28' annoteText='MergeTargetTermId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a28' type='InternalIdentifier' use='optional' />\r\n    <!-- <xs:annotation attribName='a10' annoteText='SourceId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a10' type='InternalIdentifier' use='optional' />\r\n    <!-- <xs:annotation attribName='a30' annoteText='AddToLog'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a30' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a55' annoteText='ChangeData'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a55' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a5' annoteText='Action'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a5' type='CommandAction' use='required' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TL' typeName='SerializedECMTermLabelTableRowBase' annoteRowText='ECMTermLabel'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermLabelTableRowBase'>\r\n    <!-- <xs:annotation attribName='a33' annoteText='LCID'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a33' type='LCID' use='required' />\r\n    <!-- <xs:annotation attribName='a32' annoteText='Label'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a32' type='xs:string' use='required' />\r\n    <!-- <xs:annotation attribName='a31' annoteText='IsDefault'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a31' type='xs:boolean' use='optional' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TL' typeName='SerializedECMTermLabelTableRowForRead' annoteRowText='ECMTermLabel'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermLabelTableRowForRead'>\r\n    <xs:complexContent>\r\n      <xs:extension base='SerializedECMTermLabelTableRowBase'>\r\n        <!-- <xs:annotation attribName='a34' annoteText='TermId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a34' type='InternalIdentifier' use='required' />\r\n      </xs:extension>\r\n    </xs:complexContent>\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TL' typeName='SerializedECMTermLabelTableRowForWrite' annoteRowText='ECMTermLabel'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermLabelTableRowForWrite'>\r\n    <xs:complexContent>\r\n      <xs:extension base='SerializedECMTermLabelTableRowBase'>\r\n        <!-- <xs:annotation attribName='a5' annoteText='Action'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a5' type='CommandActionBasic' use='required' />\r\n        <!-- <xs:annotation attribName='a35' annoteText='IsKeyword'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a35' type='xs:boolean' use='optional' />\r\n      </xs:extension>\r\n    </xs:complexContent>\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TD' typeName='SerializedECMTermDescriptionTableRowBase' annoteRowText='ECMTermDescription'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermDescriptionTableRowBase'>\r\n    <!-- <xs:annotation attribName='a33' annoteText='LCID'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a33' type='LCID' use='required' />\r\n    <!-- <xs:annotation attribName='a11' annoteText='Description'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a11' type='xs:string' use='required' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TD' typeName='SerializedECMTermDescriptionTableRowForRead' annoteRowText='ECMTermDescription'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermDescriptionTableRowForRead'>\r\n    <xs:complexContent>\r\n      <xs:extension base='SerializedECMTermDescriptionTableRowBase'>\r\n        <!-- <xs:annotation attribName='a34' annoteText='TermId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a34' type='InternalIdentifier' use='required' />\r\n      </xs:extension>\r\n    </xs:complexContent>\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TD' typeName='SerializedECMTermDescriptionTableRowForWrite' annoteRowText='ECMTermDescription'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermDescriptionTableRowForWrite'>\r\n    <xs:complexContent>\r\n      <xs:extension base='SerializedECMTermDescriptionTableRowBase'>\r\n        <!-- <xs:annotation attribName='a5' annoteText='Action'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a5' type='CommandActionBasic' use='required' />\r\n      </xs:extension>\r\n    </xs:complexContent>\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TP' typeName='SerializedECMTermPropertyTableRowBase' annoteRowText='ECMTermProperty'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermPropertyTableRowBase'>\r\n    <!-- <xs:annotation attribName='a37' annoteText='PropertyName'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a37' type='xs:string' use='required' />\r\n    <!-- <xs:annotation attribName='a38' annoteText='PropertyValue'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a38' type='xs:string' use='optional' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TP' typeName='SerializedECMTermPropertyTableRowForRead' annoteRowText='ECMTermProperty'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermPropertyTableRowForRead'>\r\n    <xs:complexContent>\r\n      <xs:extension base='SerializedECMTermPropertyTableRowBase'>\r\n        <!-- <xs:annotation attribName='a34' annoteText='TermId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a34' type='InternalIdentifier' use='required' />\r\n        <!-- <xs:annotation attribName='a24' annoteText='TermSetId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a24' type='InternalIdentifier' use='required' />\r\n      </xs:extension>\r\n    </xs:complexContent>\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TP' typeName='SerializedECMTermPropertyTableRowForWrite' annoteRowText='ECMTermProperty'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermPropertyTableRowForWrite'>\r\n    <xs:complexContent>\r\n      <xs:extension base='SerializedECMTermPropertyTableRowBase'>\r\n        <!-- <xs:annotation attribName='a5' annoteText='Action'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a5' type='CommandActionBasic' use='required' />\r\n        <!-- <xs:annotation attribName='a24' annoteText='TermSetId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a24' type='InternalIdentifier' use='optional' />\r\n      </xs:extension>\r\n    </xs:complexContent>\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TM' typeName='SerializedECMTermSetMembershipTableRowBase' annoteRowText='ECMTermSetMembership'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermSetMembershipTableRowBase'>\r\n    <!-- <xs:annotation attribName='a24' annoteText='TermSetId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a24' type='InternalIdentifier' use='required' />\r\n    <!-- <xs:annotation attribName='a25' annoteText='ParentTermId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a25' type='InternalIdentifier' use='optional' />\r\n    <!-- <xs:annotation attribName='a17' annoteText='AvailableForTagging'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a17' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a26' annoteText='IsSource'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a26' type='xs:boolean' use='optional' />\r\n    <!-- <xs:annotation attribName='a67' annoteText='CustomSortOrder'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a67' type='xs:string' use='optional' />\r\n    <!-- <xs:annotation attribName='a74' annoteText='PinSourceTermSetId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a74' type='InternalIdentifier' use='optional' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TM' typeName='SerializedECMTermSetMembershipTableRowForRead' annoteRowText='ECMTermSetMembership'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermSetMembershipTableRowForRead'>\r\n    <xs:complexContent>\r\n      <xs:extension base='SerializedECMTermSetMembershipTableRowBase'>\r\n        <!-- <xs:annotation attribName='a34' annoteText='TermId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a34' type='InternalIdentifier' use='required' />\r\n        <!-- <xs:annotation attribName='a39' annoteText='IdPath'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a39' type='xs:string' use='required' />\r\n        <!-- <xs:annotation attribName='a40' annoteText='Path'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a40' type='xs:string' use='optional'/>\r\n        <!-- <xs:annotation attribName='a71' annoteText='FullGuidPath'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a71' type='xs:string' use='optional'/>\r\n        <!-- <xs:annotation attribName='a43' annoteText='ParentTermGuid'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a43' type='ser:guid' use='optional'/>\r\n        <!-- <xs:annotation attribName='a42' annoteText='TermSetName'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a42' type='xs:string' use='optional'/>\r\n        <!-- <xs:annotation attribName='a41' annoteText='TermSetGuid'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a41' type='ser:guid' use='optional'/>\r\n        <!-- <xs:annotation attribName='a15' annoteText='Type'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a15' type='TermSetType' use='optional'/>\r\n      </xs:extension>\r\n    </xs:complexContent>\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='TM' typeName='SerializedECMTermSetMembershipTableRowForWrite' annoteRowText='ECMTermSetMembership'  annoteType='ElementTableRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMTermSetMembershipTableRowForWrite'>\r\n    <xs:complexContent>\r\n      <xs:extension base='SerializedECMTermSetMembershipTableRowBase'>\r\n        <!-- <xs:annotation attribName='a5' annoteText='Action'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a5' type='CommandAction' use='required' />\r\n        <!-- <xs:annotation attribName='a46' annoteText='SourceTermSetId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a46' type='InternalIdentifier' use='optional' />\r\n        <!-- <xs:annotation attribName='a47' annoteText='SourceParentTermId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n        <xs:attribute name='a47' type='InternalIdentifier' use='optional' />\r\n      </xs:extension>\r\n    </xs:complexContent>\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='GIds' typeName='SerializedECMGroupIdsTableRow' annoteResultAliasRowText='proc_ECM_GetSessionData.ResultSet1'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMGroupIdsTableRow'>\r\n    <!-- <xs:annotation attribName='a6' annoteText='Id'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a6' type='InternalIdentifier' use='required' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='GTSIds' typeName='SerializedECMGroupTermSetIdsTableRow' annoteResultAliasRowText='proc_ECM_GetGroups.ResultSet2'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMGroupTermSetIdsTableRow'>\r\n    <!-- <xs:annotation attribName='a1' annoteText='GroupId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a1' type='InternalIdentifier' use='required' />\r\n    <!-- <xs:annotation attribName='a6' annoteText='Id'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a6' type='InternalIdentifier' use='required' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='RT' typeName='SerializedECMRootTermTableRow' annoteResultAliasRowText='proc_ECM_GetTermSets.ResultSet1'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMRootTermTableRow'>\r\n    <!-- <xs:annotation attribName='a24' annoteText='TermSetId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a24' type='InternalIdentifier' use='required' />\r\n    <!-- <xs:annotation attribName='a34' annoteText='TermId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a34' type='InternalIdentifier' use='required' />\r\n  </xs:complexType>\r\n  <!-- <xs:annotation elementName='CT' typeName='SerializedECMChildTermTableRow' annoteResultAliasRowText='proc_ECM_GetTerms.ResultSet5 or 10'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n  <xs:complexType name='SerializedECMChildTermTableRow'>\r\n    <!-- <xs:annotation attribName='a25' annoteText='ParentTermId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a25' type='InternalIdentifier' use='required' />\r\n    <!-- <xs:annotation attribName='a24' annoteText='TermSetId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a24' type='InternalIdentifier' use='required' />\r\n    <!-- <xs:annotation attribName='a57' annoteText='ChildTermId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n    <xs:attribute name='a57' type='InternalIdentifier' use='required' />\r\n  </xs:complexType>\r\n\r\n  <xs:complexType name='WriteRoot' >\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='1' maxOccurs='1' name='Partition' type='WritePartionIndicator' />\r\n            <xs:choice minOccurs='0' maxOccurs='unbounded'>\r\n              <!-- <xs:annotation elementName='G' typeName='SerializedECMGroupTableRow' annoteRowText='ECMGroup'  annoteType='ElementTableRow' annotation='1' /> -->\r\n              <xs:element name='G' type='SerializedECMGroupTableRow' />\r\n              <!-- <xs:annotation elementName='TS' typeName='SerializedECMTermSetTableRow' annoteRowText='ECMTermSet'  annoteType='ElementTableRow' annotation='1' /> -->\r\n              <xs:element name='TS' type='SerializedECMTermSetTableRow' />\r\n              <!-- This element is sturctured differently during Write XML then in returned rows from Get methods -->\r\n              <!-- <xs:annotation elementName='T' typeName='SerializedECMTermTableRowForWrite' annoteRowText='ECMTerm'  annoteType='ElementTableRow' annotation='1' /> -->\r\n              <xs:element name='T' type='SerializedECMTermTableRowForWrite' />\r\n            </xs:choice>\r\n            <!-- <xs:annotation elementName='L' typeName='SerializedECMLanguageTableRow' annoteRowText='ECMLanguage'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='L' type='SerializedECMLanguageTableRow' />\r\n            <!-- <xs:annotation elementName='P' typeName='SerializedECMPermissionTableRow' annoteRowText='ECMPermission'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='P' type='SerializedECMPermissionTableRow' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- GetSessionData(Guid partitionId) -->\r\n  <xs:complexType name='GetSessionDataRoot' >\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <!-- <xs:annotation elementName='L' typeName='SerializedECMLanguageTableRow' annoteRowText='ECMLanguage'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='L' type='SerializedECMLanguageTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='GIds' typeName='SerializedECMGroupIdsTableRow' annoteResultAliasRowText='proc_ECM_GetSessionData.ResultSet1'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n            <xs:element name='GIds' type='SerializedECMGroupIdsTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='P' typeName='SerializedECMPermissionTableRow' annoteRowText='ECMPermission'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='P' type='SerializedECMPermissionTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='SGId' typeName='SystemGroupIdIndicator' annoteResultText='proc_ECM_GetSessionData.ResultSet3'  annoteType='ElementResultSetIndicatorViewRow' annotation='1' /> -->\r\n            <xs:element minOccurs='0' maxOccurs='1' name='SGId' type='SystemGroupIdIndicator' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='KTSId' typeName='KeywordTermSetIdIndicator' annoteResultText='proc_ECM_GetSessionData.ResultSet4'  annoteType='ElementResultSetIndicatorViewRow' annotation='1' /> -->\r\n            <xs:element minOccurs='0' maxOccurs='1' name='KTSId' type='KeywordTermSetIdIndicator' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='OTSId' typeName='OrphanedTermSetIdIndicator' annoteResultText='proc_ECM_GetSessionData.ResultSet5'  annoteType='ElementResultSetIndicatorViewRow' annotation='1' /> -->\r\n            <xs:element minOccurs='0' maxOccurs='1' name='OTSId' type='OrphanedTermSetIdIndicator' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='CL' typeName='SerializedECMChangeLogTableTimeOnlyRow' annoteResultText='proc_ECM_GetSessionData.ResultSet6'  annoteType='ElementResultSetIndicatorViewRow' annotation='1' /> -->\r\n            <xs:element minOccurs='1' maxOccurs='1' name='CL' type='SerializedECMChangeLogTableTimeOnlyRow' />\r\n            <!-- <xs:annotation elementName='partition' typeName='NewPartitionIndicator' annoteResultText='partition'  annoteType='ElementResultSetIndicatorViewRow' annotation='1' /> -->\r\n            <xs:element minOccurs='1' maxOccurs='1' name='partition' type='NewPartitionIndicator' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n\r\n  <!-- GetServiceApplicationSettings() and GetServiceSettings(Guid partitionId) -->\r\n  <xs:complexType name='GetServiceSettingsRoot' >\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element name='SS' type='SerializedECMServiceSettingsTableRow' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- \r\n    This root is used for the return XML from:\r\n    - GetGroupByGuid(Guid partitionId, Guid groupGuid)\r\n    - GetGroups(Guid partitionId, List<int> groupIds) -->\r\n  <xs:complexType name='GetGroupsRoot' >\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <!-- <xs:annotation elementName='G' typeName='SerializedECMGroupTableRow' annoteRowText='ECMGroup'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='G' type='SerializedECMGroupTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='P' typeName='SerializedECMPermissionTableRow' annoteRowText='ECMPermission'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='P' type='SerializedECMPermissionTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='GTSIds' typeName='SerializedECMGroupTermSetIdsTableRow' annoteResultAliasRowText='proc_ECM_GetGroups.ResultSet2'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n            <xs:element name='GTSIds' type='SerializedECMGroupTermSetIdsTableRow' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- This root is used for the return XML from:\r\n    - GetSitesContainingTerms(Guid partitionId, Dictionary<Guid, List<Guid>> termSetIdMappings) -->\r\n  <!-- This is where the UT element for the SerializedUsedTermsTableRow would go.  Traffic not captured yet -->\r\n\r\n  <!-- This root is used for the return XML from:\r\n    - GetChanges(Guid partitionId, DateTime sinceTime, int? groupId, int? termSetId, ChangedItemType? changedItemType, ChangedOperationType? changedOperationType) \r\n    - GetChangeTime(Guid partitionId, Guid? groupGuid, Guid? termSetGuid) -->\r\n  <!-- This is where the CL element for the SerializedChangeLogTableRow would go.  Traffic not captured yet -->\r\n  <xs:simpleType name='UserName'>\r\n    <xs:restriction base='xs:string'>\r\n      <xs:length value='255'/>\r\n    </xs:restriction>\r\n  </xs:simpleType>\r\n  <xs:complexType name='SerializedECMChangeLogTableRow'>\r\n    <!-- PartitionId -->\r\n    <xs:attribute name='a0' type='ser:guid' use='required' />\r\n    <!-- GroupUniqueId -->\r\n    <xs:attribute name='a48' type='ser:guid' use='optional' />\r\n    <!-- \tTermSetUniqueId -->\r\n    <xs:attribute name='a49' type='ser:guid' use='optional' />\r\n    <!-- \tObjectUniqueId -->\r\n    <xs:attribute name='a50' type='ser:guid' use='optional' />\r\n    <!-- \tObjectId -->\r\n    <xs:attribute name='a51' type='InternalIdentifier' use='optional' />\r\n    <!-- \tObjectType -->\r\n    <xs:attribute name='a52' type='mst:ChangedItemType' use='required' />\r\n    <!-- \tChangeType -->\r\n    <xs:attribute name='a53' type='mst:ChangedOperationType' use='required' />\r\n    <!-- \tChangeTime -->\r\n    <xs:attribute name='a54' type='xs:dateTime' use='required' />\r\n    <!-- \tChangeData -->\r\n    <xs:attribute name='a55' type='xs:string' use='optional' />\r\n    <!-- \tModifiedBy -->\r\n    <xs:attribute name='a56' type='UserName' use='optional' />\r\n  </xs:complexType>\r\n  <xs:complexType name='GetChangesRoot' >\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='0' maxOccurs='unbounded' name='CL' type='SerializedECMChangeLogTableRow' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n  <xs:complexType name='SerializedECMChangeLogTableTimeOnlyRow'>\r\n    <!-- \tChangeTime -->\r\n    <xs:attribute name='a54' type='xs:dateTime' use='optional' />\r\n  </xs:complexType>\r\n  <xs:complexType name='GetChangeTimeRoot' >\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='1' maxOccurs='1' name='CL' type='SerializedECMChangeLogTableTimeOnlyRow' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- This root is used for the return XML from:\r\n    - GetTerm(Guid partitionId, Guid termGuid, int termSetId) \r\n    - GetTerms(Guid partitionId, ICollection<int> termIds) \r\n    - GetTermSetWithAllTerms(Guid partitionId, Guid termSetGuid, bool includeDeprecated, bool limitMembership) \r\n    - GetDescendentTerms(Guid partitionId, int termSetId, int termId) -->\r\n  <xs:complexType name='GetTermRoot' >\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <!-- <xs:annotation elementName='T' typeName='SerializedECMTermTableRowForRead' annoteRowText='ECMTerm'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='T' type='SerializedECMTermTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TL' typeName='SerializedECMTermLabelTableRowForRead' annoteRowText='ECMTermLabel'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TL' type='SerializedECMTermLabelTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TD' typeName='SerializedECMTermDescriptionTableRowForRead' annoteRowText='ECMTermDescription'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TD' minOccurs='0' type='SerializedECMTermDescriptionTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TM' typeName='SerializedECMTermSetMembershipTableRowForRead' annoteRowText='ECMTermSetMembership'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TM' type='SerializedECMTermSetMembershipTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TP' typeName='SerializedECMTermPropertyTableRowForRead' annoteRowText='ECMTermProperty'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TP' minOccurs='0' type='SerializedECMTermPropertyTableRowForRead' />\r\n            <xs:element minOccurs='0' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='CT' typeName='SerializedECMChildTermTableRow' annoteResultAliasRowText='proc_ECM_GetTerms.ResultSet5 or 10'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n            <xs:element name='CT' minOccurs='0' type='SerializedECMChildTermTableRow' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- This root is used for the return XML from:\r\n    - GetTermSets(Guid partitionId, ICollection<int> termSetIds) -->\r\n  <xs:complexType name='GetTermSetRoot' >\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <!-- <xs:annotation elementName='TS' typeName='SerializedECMTermSetTableRow' annoteRowText='ECMTermSet'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TS' type='SerializedECMTermSetTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='RT' typeName='SerializedECMRootTermTableRow' annoteResultAliasRowText='proc_ECM_GetTermSets.ResultSet1'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n            <xs:element name='RT' type='SerializedECMRootTermTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TP' typeName='SerializedECMTermPropertyTableRowForRead' annoteRowText='ECMTermProperty'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TP' type='SerializedECMTermPropertyTableRowForRead' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n    <!-- This root is used for the return XML from:\r\n    - SearchAllTermSetsByProperty(string propertyName, string propertyValue, int resultSize, int startId)   -->  \r\n    <xs:complexType name='SearchAllTermSetsByPropertyRoot'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='0' maxOccurs='unbounded' name='TP'>\r\n              <xs:complexType>\r\n                <!-- PartitionId -->\r\n                <xs:attribute name='a0' type='ser:guid' use='required' />\r\n                <!-- TermsetId -->\r\n                <xs:attribute name='a24' type='xs:int' use='required' />\r\n                <!-- PropertyName -->\r\n                <xs:attribute name='a37' type='xs:string' use='required' />\r\n                <!-- PropertyValue -->\r\n                <xs:attribute name='a38' type='xs:string' use='required' />\r\n              </xs:complexType>\r\n            </xs:element>\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- This root is used for the return XML from:\r\n    - GetChangedTermSets(DateTime sinceTime, string propertyName, string propertyValue)   -->\r\n  <xs:complexType name='GetChangedTermSetsRoot'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='0' maxOccurs='unbounded' name='CL'>\r\n              <xs:complexType>\r\n                <!-- PartitionId -->\r\n                <xs:attribute name='a0' type='ser:guid' use='required' />\r\n                <!-- TermSetUniqueId -->\r\n                <xs:attribute name='a49' type='ser:guid' use='required' />\r\n                <!-- MaxChangeTime -->\r\n                <xs:attribute name='a73' type='xs:dateTime' use='required' />\r\n              </xs:complexType>\r\n            </xs:element>\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n  \r\n  <!-- This root is used for the return XML from:\r\n    - GetTermSets(Guid partitionId, ICollection<Guid> termSetGuids) \r\n    - GetTermSetsByLabel(Guid rawPartitionId, string[] labels, int? lcid)\r\n    - SearchTermSetByName(Guid rawPartitionId, string termSetName) -->\r\n  <xs:complexType name='GetGroupsAndTermSetsRoot' >\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <!-- <xs:annotation elementName='G' typeName='SerializedECMGroupTableRow' annoteRowText='ECMGroup'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='G' type='SerializedECMGroupTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='P' typeName='SerializedECMPermissionTableRow' annoteRowText='ECMPermission'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='P' type='SerializedECMPermissionTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='GTSIds' typeName='SerializedECMGroupTermSetIdsTableRow' annoteResultAliasRowText='proc_ECM_GetGroups.ResultSet2'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n            <xs:element name='GTSIds' type='SerializedECMGroupTermSetIdsTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n\r\n\r\n            <!-- <xs:annotation elementName='TS' typeName='SerializedECMTermSetTableRow' annoteRowText='ECMTermSet'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TS' type='SerializedECMTermSetTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='RT' typeName='SerializedECMRootTermTableRow' annoteResultAliasRowText='proc_ECM_GetTermSets.ResultSet1'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n            <xs:element name='RT' type='SerializedECMRootTermTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TP' typeName='SerializedECMTermPropertyTableRowForRead' annoteRowText='ECMTermProperty'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TP' type='SerializedECMTermPropertyTableRowForRead' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- This root is used for the return XML from:\r\n    - SearchTermByLabel(Guid partitionId, int? termSetId, int? anchorId, string label, int? lcid, bool defaultLabelOnly, StringMatchOption stringMatchOption, int resultCollectionSize, bool getFullPath, int? defaultLcid, bool isOptimized) \r\n    - SearchTermByProperty(Guid partitionId, int? termSetId, string propertyName, string propertyValue, StringMatchOption stringMatchOption, int resultCollectionSize) -->\r\n  <!--\r\n  <xs:complexType name='SearchedTermsRootInTermSet' >\r\n  Eliminated as identical to GetTermRoot\r\n  -->\r\n\r\n  <xs:complexType name='SearchedTermsRootOptimized' >\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n\r\n            <!-- <xs:annotation elementName='TS' typeName='SerializedECMTermSetTableRow' annoteRowText='ECMTermSet'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element minOccurs='0' maxOccurs='unbounded' name='TS' type='SerializedECMTermSetTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n\r\n\r\n            <!-- <xs:annotation elementName='T' typeName='SerializedECMTermTableRowForRead' annoteRowText='ECMTerm'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='T' type='SerializedECMTermTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TL' typeName='SerializedECMTermLabelTableRowForRead' annoteRowText='ECMTermLabel'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TL' type='SerializedECMTermLabelTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TD' typeName='SerializedECMTermDescriptionTableRowForRead' annoteRowText='ECMTermDescription'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TD' type='SerializedECMTermDescriptionTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TM' typeName='SerializedECMTermSetMembershipTableRowForRead' annoteRowText='ECMTermSetMembership'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TM' type='SerializedECMTermSetMembershipTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TP' typeName='SerializedECMTermPropertyTableRowForRead' annoteRowText='ECMTermProperty'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TP' type='SerializedECMTermPropertyTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='CT' typeName='SerializedECMChildTermTableRow' annoteResultAliasRowText='proc_ECM_GetTerms.ResultSet5 or 10'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n            <xs:element name='CT' type='SerializedECMChildTermTableRow' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n  <xs:complexType name='SearchedTermsRootStandard' >\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n\r\n            <!-- <xs:annotation elementName='G' typeName='SerializedECMGroupTableRow' annoteRowText='ECMGroup'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='G' type='SerializedECMGroupTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='P' typeName='SerializedECMPermissionTableRow' annoteRowText='ECMPermission'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='P' type='SerializedECMPermissionTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='GTSIds' typeName='SerializedECMGroupTermSetIdsTableRow' annoteResultAliasRowText='proc_ECM_GetGroups.ResultSet2'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n            <xs:element name='GTSIds' type='SerializedECMGroupTermSetIdsTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n\r\n\r\n            <!-- <xs:annotation elementName='TS' typeName='SerializedECMTermSetTableRow' annoteRowText='ECMTermSet'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TS' type='SerializedECMTermSetTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='RT' typeName='SerializedECMRootTermTableRow' annoteResultAliasRowText='proc_ECM_GetTermSets.ResultSet1'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n            <xs:element name='RT' type='SerializedECMRootTermTableRow' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n\r\n\r\n            <!-- <xs:annotation elementName='T' typeName='SerializedECMTermTableRowForRead' annoteRowText='ECMTerm'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='T' type='SerializedECMTermTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TL' typeName='SerializedECMTermLabelTableRowForRead' annoteRowText='ECMTermLabel'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TL' type='SerializedECMTermLabelTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TD' typeName='SerializedECMTermDescriptionTableRowForRead' annoteRowText='ECMTermDescription'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TD' type='SerializedECMTermDescriptionTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TM' typeName='SerializedECMTermSetMembershipTableRowForRead' annoteRowText='ECMTermSetMembership'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TM' type='SerializedECMTermSetMembershipTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='TP' typeName='SerializedECMTermPropertyTableRowForRead' annoteRowText='ECMTermProperty'  annoteType='ElementTableRow' annotation='1' /> -->\r\n            <xs:element name='TP' type='SerializedECMTermPropertyTableRowForRead' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='NextResult' />\r\n            <!-- <xs:annotation elementName='CT' typeName='SerializedECMChildTermTableRow' annoteResultAliasRowText='proc_ECM_GetTerms.ResultSet5 or 10'  annoteType='ElementResultSetViewRow' annotation='1' /> -->\r\n            <xs:element name='CT' type='SerializedECMChildTermTableRow' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- Placeholder type used for methods that return different types in different cases.\r\n  The prose describes which of the three possibilities this type will actually conform to.\r\n\r\n  This root is used for the return XML from:\r\n    - SearchTermByLabel(Guid partitionId, int? termSetId, int? anchorId, string label, int? lcid, bool defaultLabelOnly, StringMatchOption stringMatchOption, int resultCollectionSize, bool getFullPath, int? defaultLcid, bool isOptimized) \r\n    [1] GetTermRoot is returned if termSetId is not null\r\n    [2] Otherwise, SearchedTermsRootOptimized is used if isOptimized is true (termSetId == null)\r\n    [3] Otherwise, SearchedTermsRootStandard is used (both termSetId == null && isOptimized == false).\r\n    \r\n    - SearchTermByProperty(Guid partitionId, int? termSetId, string propertyName, string propertyValue, StringMatchOption stringMatchOption, int resultCollectionSize)\r\n    [1] GetTermRoot is returned if termSetId is not null\r\n    [3] Otherwise, SearchedTermsRootStandard is used.(termSetId == null)\r\n    -->\r\n  <xs:complexType name='SearchedTermsRoot' >\r\n    <xs:sequence>\r\n      <xs:any />\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- Forces referenced types to be in shared types section. \r\n  Required because the SearchedTermsRoot type only references the \r\n  other search types in prose, which confuses WSInfo1.exe into making one of them not shared.\r\n  \r\n  This fake type is suppresed in techbook.xml so it is not in the doc -->\r\n  <xs:complexType name='HACKFakeTypeForcesAllSearchRootTypesToShared' >\r\n    <xs:sequence>\r\n      <xs:element name='s1' type='GetTermRoot' />\r\n      <xs:element name='s2' type='SearchedTermsRootOptimized' />\r\n      <xs:element name='s3' type='SearchedTermsRootStandard' />\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- proc_ECM_AddLanguage: ChangedItemType = TermStore, ChangedOperationType = Add -->\r\n  <!-- proc_ECM_DeleteLanguage:: ChangedItemType = TermStore, ChangedOperationType = Delete -->\r\n  <xs:simpleType name='ChangeDataForAddOrDeleteLanguage'>\r\n    <xs:restriction base='LCID'/>\r\n  </xs:simpleType>\r\n\r\n  <!-- proc_ECM_SetDefaultLanguage:: ChangedItemType = TermStore, ChangedOperationType = Edit -->\r\n  <xs:complexType name='ChangeDataForSetDefaultLanguage'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Data'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='1' maxOccurs='1' name='FromLanguage' type='LCID' />\r\n            <xs:element minOccurs='1' maxOccurs='1' name='ToLanguage' type='LCID' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n\r\n  <!-- proc_ECM_AddTermSetMembership: ChangedItemType = TermStore, ChangedOperationType = Add -->\r\n  <xs:complexType name='ChangeDataForAddTermSetMembership'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Data'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='1' maxOccurs='1' name='PTId' type='InternalIdentifier' />\r\n            <!-- parent term id -->\r\n            <xs:element minOccurs='0' maxOccurs='1' name='SourceId' type='InternalIdentifier' />\r\n            <!-- when no SourceId specified -->\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- proc_ECM_UpdateTermSetMembership: ChangedItemType = Term, ChangedOperationType = Move. Only called when term moved inside termset -->\r\n  <!-- proc_ECM_MoveTermSetMembership: ChangedItemType = Term, ChangedOperationType = Move. Always called -->\r\n  <xs:complexType name='ChangeDataForMoveOrUpdateTermSetMembership'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Data'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='1' maxOccurs='1' name='PTId' type='InternalIdentifier' />\r\n            <!-- parent term id -->\r\n            <xs:element minOccurs='1' maxOccurs='1' name='STSId' type='InternalIdentifier' />\r\n            <!-- term set id -->\r\n            <!-- source term id when move -->\r\n            <xs:element minOccurs='1' maxOccurs='1' name='SPTId' type='InternalIdentifier' />\r\n            <!-- previous parent term id -->\r\n            <!-- source parent term id when move -->\r\n            <xs:element minOccurs='0' maxOccurs='unbounded' name='row'>\r\n              <!-- affected child term ids -->\r\n              <xs:complexType>\r\n                <xs:attribute name='TId' type='InternalIdentifier' use='required' />\r\n              </xs:complexType>\r\n            </xs:element>\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n\r\n  <!-- proc_ECM_CreatePermission:: ChangedItemType = TermStore, ChangedOperationType = Edit, ChangeData is NULL -->\r\n  <!-- proc_ECM_UpdatePermission:: ChangedItemType = TermStore, ChangedOperationType = Edit, ChangeData is NULL -->\r\n  <!-- proc_ECM_DeletePermission: ChangedItemType = TermStore, ChangedOperationType = Edit. ChangeData is NULL -->\r\n\r\n\r\n  <!-- proc_ECM_CreateTermSet: ChangedItemType = TermSet, ChangedOperationType = Add (if Source id is not specified) or Copy-->\r\n  <xs:complexType name='ChangeDataForAddTermSet'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='0' maxOccurs='1' name='Data'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='0' maxOccurs='1' name='FromTermSetId' type='InternalIdentifier' />\r\n            <!-- if source id is specified-->\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- proc_ECM_UpdateTermSet: ChangedItemType = TermSet, ChangedOperationType = Move (if group id changed) or Edit-->\r\n  <xs:complexType name='ChangeDataForUpdateTermSet'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='0' maxOccurs='1' name='Data'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='0' maxOccurs='1' name='FromGroupGuid' type='ser:guid' />\r\n            <!-- if source id is specified-->\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n  <!-- proc_ECM_DeleteTermSet: ChangedItemType = TermSet, ChangedOperationType = Delete. ChangeData is NULL-->\r\n\r\n  <!-- proc_ECM_UpdateTerm: ChangedItemType = Term, ChangedOperationType = Update. -->\r\n  <xs:complexType name='ChangeDataForUpdateTerm'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='0' maxOccurs='1' name='Data'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='0' maxOccurs='1' name='E' type='xs:string' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n  \r\n  <!-- proc_ECM_DeleteTerm: ChangedItemType = Term, ChangedOperationType = Delete. called if a row was deleted.-->\r\n  <xs:complexType name='ChangeDataForDeleteTerm'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='0' maxOccurs='1' name='Data'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='1' maxOccurs='1' name='PTId' type='InternalIdentifier' />\r\n            <!-- parent term id of the deleted term-->\r\n            <xs:element minOccurs='1' maxOccurs='unbounded' name='row'>\r\n              <!-- term ids of all deleted terms-->\r\n              <xs:complexType>\r\n                <xs:attribute name='TId' type='InternalIdentifier' use='required' />\r\n              </xs:complexType>\r\n            </xs:element>\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- proc_ECM_MergeTerm: ChangedItemType = Term, ChangedOperationType = Merge. Always called -->\r\n  <xs:complexType name='ChangeDataForMergeTerm'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Data'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='1' maxOccurs='1' name='TTId' type='InternalIdentifier' />\r\n            <!-- new term id of the source term (target term id) -->\r\n            <xs:element minOccurs='1' maxOccurs='1' name='PTId' type='InternalIdentifier' />\r\n            <!-- new parent term id for the source term-->\r\n            <xs:element minOccurs='0' maxOccurs='unbounded' name='row'>\r\n              <!-- affected child term ids -->\r\n              <xs:complexType>\r\n                <xs:attribute name='TId' type='InternalIdentifier' use='required' />\r\n              </xs:complexType>\r\n            </xs:element>\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- proc_ECM_AddUsedTerm: ChangedItemType = Site, ChangedOperationType = Add -->\r\n  <xs:complexType name='ChangeDataForAddUsedTerm'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Data'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='1' maxOccurs='1' name='SiteGuid' type='ser:guid' />\r\n            <!-- Site Guid Id -->\r\n            <xs:element minOccurs='1' maxOccurs='1' name='TermSetId' type='ser:guid' />\r\n            <!-- Term Set Unique Identifier -->\r\n            <xs:element minOccurs='1' maxOccurs='1' name='TermId' type='ser:guid' />\r\n            <!-- Term Unique Identifier -->\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- proc_ECM_LogRestore: ChangedItemType = TermStore, ChangedOperationType = Restore. -->\r\n  <xs:complexType name='ChangeDataForRestoreTermStore'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Data'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='1' maxOccurs='1' name='IsFullFarmRestore' type='xs:boolean' />\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n\t<!-- proc_ECM_CreateGroup: ChangedItemType = Group, ChangedOperationType = Add. ChangeData is NULL -->\r\n  <!-- proc_ECM_UpdateGroup: ChangedItemType = Group, ChangedOperationType = Edit. ChangeData is NULL -->\r\n  <!-- proc_ECM_DeleteGroup: ChangedItemType = Group, ChangedOperationType = Delete. ChangeData is NULL -->\r\n\r\n\r\n  <xs:complexType name='WorkflowData'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='WorkflowAssociations'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element name='WorkflowAssociation' minOccurs='1' maxOccurs='unbounded'>\r\n              <xs:complexType>\r\n                <xs:sequence>\r\n                  <xs:element name='object' minOccurs='1' maxOccurs='1'>\r\n                    <xs:complexType>\r\n                      <xs:sequence>\r\n                        <xs:choice minOccurs='19' maxOccurs='19'>\r\n                          <xs:element minOccurs='16' maxOccurs='16' name='sFld'>\r\n                            <xs:complexType mixed='true'>\r\n                              <xs:sequence minOccurs='0' maxOccurs='1'>\r\n                                <xs:element minOccurs='23' maxOccurs='23' name='sFld'>\r\n                                  <xs:complexType>\r\n                                    <xs:simpleContent>\r\n                                      <xs:extension base='xs:string'>\r\n                                        <xs:attribute name='type' type='xs:string' use='required' />\r\n                                      </xs:extension>\r\n                                    </xs:simpleContent>\r\n                                  </xs:complexType>\r\n                                </xs:element>\r\n                              </xs:sequence>\r\n                              <xs:attribute name='type' type='xs:string' use='required' />\r\n                              <xs:attribute name='name' type='xs:string' use='required' />\r\n                            </xs:complexType>\r\n                          </xs:element>\r\n                          <xs:element minOccurs='3' maxOccurs='3' name='fld'>\r\n                            <xs:complexType>\r\n                              <xs:simpleContent>\r\n                                <xs:extension base='xs:string'>\r\n                                  <xs:attribute name='type' type='xs:string' use='required' />\r\n                                  <xs:attribute name='name' type='xs:string' use='required' />\r\n                                </xs:extension>\r\n                              </xs:simpleContent>\r\n                            </xs:complexType>\r\n                          </xs:element>\r\n                        </xs:choice>\r\n                      </xs:sequence>\r\n                      <xs:attribute name='type' type='xs:string' use='required' />\r\n                    </xs:complexType>\r\n                  </xs:element>\r\n                </xs:sequence>\r\n              </xs:complexType>\r\n            </xs:element>\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- GetChangesForListSync(DateTime sinceTime, Guid webAppId) -->\r\n  <xs:complexType name='GetChangesForListSyncRoot'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='0' maxOccurs='unbounded' name='T'>\r\n              <xs:complexType>\r\n                <!-- PartitionId -->\r\n                <xs:attribute name='a0' type='ser:guid' use='required' />\r\n                <!-- SiteGuid -->\r\n                <xs:attribute name='a60' type='ser:guid' use='required' />\r\n                <!-- GroupUniqueId -->\r\n                <xs:attribute name='a48' type='ser:guid' use='optional' />\r\n                <!-- TermSetUniqueId -->\r\n                <xs:attribute name='a49' type='ser:guid' use='optional' />\r\n                <!-- ObjectUniqueId -->\r\n                <xs:attribute name='a50' type='ser:guid' use='optional' />\r\n                <!-- ObjectId -->\r\n                <xs:attribute name='a51' type='InternalIdentifier' use='optional' />\r\n                <!-- ObjectType -->\r\n                <xs:attribute name='a52' type='mst:ChangedItemType' use='required' />\r\n                <!-- ChangeType -->\r\n                <xs:attribute name='a53' type='mst:ChangedOperationType' use='required' />\r\n                <!-- ChangeTime -->\r\n                <xs:attribute name='a54' type='xs:dateTime' use='required' />\r\n                <!-- ChangeData -->\r\n                <xs:attribute name='a55' type='xs:string' use='optional' />\r\n                <!-- Settings -->\r\n                <xs:attribute name='a62' type='xs:string' use='required' />\r\n              </xs:complexType>\r\n            </xs:element>\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- GetChangesForFullListSync(DateTime sinceTime) -->\r\n  <xs:complexType name='GetChangesForFullListSyncRoot'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='0' maxOccurs='unbounded' name='T'>\r\n              <xs:complexType>\r\n                <!-- PartitionId -->\r\n                <xs:attribute name='a0' type='ser:guid' use='required' />\r\n                <!-- GroupUniqueId -->\r\n                <xs:attribute name='a48' type='ser:guid' use='optional' />\r\n                <!-- TermSetUniqueId -->\r\n                <xs:attribute name='a49' type='ser:guid' use='optional' />\r\n                <!-- ObjectUniqueId -->\r\n                <xs:attribute name='a50' type='ser:guid' use='optional' />\r\n                <!-- ObjectId -->\r\n                <xs:attribute name='a51' type='InternalIdentifier' use='optional' />\r\n                <!-- ObjectType -->\r\n                <xs:attribute name='a52' type='mst:ChangedItemType' use='required' />\r\n                <!-- ChangeType -->\r\n                <xs:attribute name='a53' type='mst:ChangedOperationType' use='required' />\r\n                <!-- ChangeTime -->\r\n                <xs:attribute name='a54' type='xs:dateTime' use='required' />\r\n                <!-- ChangeData -->\r\n                <xs:attribute name='a55' type='xs:string' use='optional' />\r\n                <!-- \tModifiedBy -->\r\n                <xs:attribute name='a56' type='UserName' use='optional' />\r\n              </xs:complexType>\r\n            </xs:element>\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n  <!-- GetChangesForFullListSyncForDatabase(Guid contentDatabase, DateTime sinceTime) -->\r\n  <xs:complexType name='GetChangesForFullListSyncForDatabaseRoot'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='0' maxOccurs='unbounded' name='T'>\r\n              <xs:complexType>\r\n                <!-- PartitionId -->\r\n                <xs:attribute name='a0' type='ser:guid' use='required' />\r\n                <!-- GroupUniqueId -->\r\n                <xs:attribute name='a48' type='ser:guid' use='optional' />\r\n                <!-- TermSetUniqueId -->\r\n                <xs:attribute name='a49' type='ser:guid' use='optional' />\r\n                <!-- ObjectUniqueId -->\r\n                <xs:attribute name='a50' type='ser:guid' use='optional' />\r\n                <!-- ObjectId -->\r\n                <xs:attribute name='a51' type='InternalIdentifier' use='optional' />\r\n                <!-- ObjectType -->\r\n                <xs:attribute name='a52' type='mst:ChangedItemType' use='required' />\r\n                <!-- ChangeType -->\r\n                <xs:attribute name='a53' type='mst:ChangedOperationType' use='required' />\r\n                <!-- ChangeTime -->\r\n                <xs:attribute name='a54' type='xs:dateTime' use='required' />\r\n                <!-- ChangeData -->\r\n                <xs:attribute name='a55' type='xs:string' use='optional' />\r\n                <!-- \tModifiedBy -->\r\n                <xs:attribute name='a56' type='UserName' use='optional' />\r\n              </xs:complexType>\r\n            </xs:element>\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n<!-- GetSortedChildTermIds(Guid partitionId, int termSetId, int parentTermId, int locale) -->\r\n  <xs:complexType name='GetSortedChildTermIdsRoot'>\r\n    <xs:sequence>\r\n      <xs:element minOccurs='1' maxOccurs='1' name='Root'>\r\n        <xs:complexType>\r\n          <xs:sequence>\r\n            <xs:element minOccurs='0' maxOccurs='unbounded' name='T'>\r\n              <xs:complexType>\r\n                <!-- <xs:annotation attribName='a9' annoteText='UniqueId'  annoteType='AttribColumnName' annotation='1' /> -->\r\n                <xs:attribute name='a9' type='ser:guid' use='required' />\r\n              </xs:complexType>\r\n            </xs:element>\r\n          </xs:sequence>\r\n        </xs:complexType>\r\n      </xs:element>\r\n    </xs:sequence>\r\n  </xs:complexType>\r\n\r\n</xs:schema>\r\n")]
internal sealed class MetadataWebServiceApplication : SPIisWebServiceApplication, IMetadataWebServiceApplication, IDataAccessReadWrite, IDataAccessReadOnly, ITaxonomyDatabaseMapperContext
{
	internal const string IsPartitionedPropertyName = "IsPartitioned";

	internal const string ConfigurationNameHttp = "http";

	internal const string ConfigurationNameHttps = "https";

	internal const string ApplicationIdQueryString = "appid";

	internal const string TermStoreIdQueryString = "tsid";

	internal const string SharedApplicationCreateEditLink = "/_admin/ManageMetadataService.aspx";

	private const string RelativeInstallPath = "WebServices\\Metadata";

	private const string ListName = "MetadataPackages";

	[Persisted]
	private MetadataWebServiceDatabase database;

	[Persisted]
	private bool useServiceDataMap;

	private readonly TaxonomyDatabaseMapper databaseMapper;

	public override string TypeName => Resources.GetString("ServiceApplicationName");

	protected override string InstallPath => Path.Combine(GetMOSSInstallPath(), "WebServices\\Metadata");

	protected override string VirtualPath => "MetadataWebService.svc";

	public override Guid ApplicationClassId => new Guid("B7130291-C7B0-4fff-92F3-65A6FA0E3F7C");

	public override Version ApplicationVersion => new Version(FileVersionInfo.GetVersionInfo(Assembly.GetExecutingAssembly().Location).FileVersion);

	public override SPAdministrationLink ManageLink
	{
		get
		{
			SPAdministrationLink result = null;
			try
			{
				result = ((!IsPartitioned) ? new SPAdministrationLink(SharedApplicationManageLink + "?tsid=" + DatabaseMapper.GetTermStoreIdLocal(SPServiceApplicationUtilities.DefaultPartitionId).ToString()) : new SPAdministrationLink(SharedApplicationManageLink));
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1651928882u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Failed to create ManageLink for service application '{0}'. Exception: {1}", DisplayName, ex.ToString());
			}
			return result;
		}
	}

	public override SPAdministrationLink PropertiesLink
	{
		get
		{
			SPAdministrationLink result = null;
			try
			{
				result = new SPAdministrationLink("/_admin/ManageMetadataService.aspx?appid=" + base.Id.ToString());
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1651928883u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Failed to create PropertiesLink for service application '{0}'. Exception: {1}", DisplayName, ex.ToString());
			}
			return result;
		}
	}

	internal bool IsPartitioned
	{
		get
		{
			SPPartitionOptions partitionOptions = SPServiceApplicationUtilities.GetPartitionOptions(this);
			return partitionOptions == SPPartitionOptions.UniquePartitionPerSubscription;
		}
		set
		{
			SPPartitionOptions partitionOptions = SPPartitionOptions.UniquePartitionPerSubscription;
			if (!value)
			{
				partitionOptions = SPPartitionOptions.UnPartitioned;
			}
			SPServiceApplicationUtilities.SetPartitionOptions(this, partitionOptions);
		}
	}

	internal string DatabaseName => Database.Name;

	internal string DatabaseServer => Database.ServiceInstance.NormalizedDataSource;

	internal string FailoverServer
	{
		get
		{
			string result = string.Empty;
			if (Database.FailoverServer != null)
			{
				result = Database.FailoverServer.Address;
			}
			return result;
		}
	}

	internal string SqlAuthenticationUserName => Database.Username;

	internal string SqlAuthenticationPassword => Database.Password;

	internal bool UseWindowsAuthentication => string.IsNullOrEmpty(SqlAuthenticationUserName);

	bool ITaxonomyDatabaseMapperContext.IsPartitioned => IsPartitioned;

	string ITaxonomyDatabaseMapperContext.Name => base.Name;

	MetadataWebServiceDatabase ITaxonomyDatabaseMapperContext.Database => Database;

	bool ITaxonomyDatabaseMapperContext.UseServiceDataMap
	{
		get
		{
			if (!ServerApplication.IsSPO)
			{
				return false;
			}
			return useServiceDataMap;
		}
		set
		{
			if (value && !ServerApplication.IsSPO)
			{
				throw new InvalidOperationException(Resources.GetString("ErrorInvalidOperationForServerConfiguration"));
			}
			useServiceDataMap = value;
		}
	}

	public MetadataWebServiceDatabase Database
	{
		get
		{
			return database;
		}
		private set
		{
			database = value;
		}
	}

	internal TaxonomyDatabaseMapper DatabaseMapper => databaseMapper;

	internal static string SharedApplicationManageLink => CommonUtilities.LayoutsVersionUrl + "termstoremanager.aspx";

	protected override SPNamedIisWebServiceApplicationRights[] AccessRights => new SPNamedIisWebServiceApplicationRights[3]
	{
		MetadataServiceApplicationNamedRights.MetadataRead,
		MetadataServiceApplicationNamedRights.MetadataReadMostly,
		MetadataServiceApplicationNamedRights.MetadataFull
	};

	protected override string DefaultEndpointName => "http";

	public MetadataWebServiceApplication()
	{
		databaseMapper = new TaxonomyDatabaseMapper(this);
	}

	internal MetadataWebServiceApplication(string name, MetadataWebService service, MetadataWebServiceDatabase database, SPIisWebServiceApplicationPool appPool)
		: base(name, service, appPool)
	{
		CommonUtilities.ConfirmNotNull(database, "database");
		this.database = database;
		databaseMapper = new TaxonomyDatabaseMapper(this);
	}

	internal static string GetMOSSInstallPath()
	{
		return Registry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Office Server\\16.0").GetValue("InstallPath").ToString();
	}

	public override void Provision()
	{
		string name = base.Name;
		ULS.SendTraceTag(1633776178u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' provision started.", name);
		try
		{
			database.Provision();
			base.Provision();
			Update();
			base.Status = SPObjectStatus.Online;
			Update();
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1107538u, ULSCat.msoulscat_OSRV_Taxonomy, ex, "Failed to Provision.");
			throw;
		}
		finally
		{
			ULS.SendTraceTag(1633776179u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' provision complete.", name);
		}
	}

	public override void Unprovision(bool deleteData)
	{
		string name = base.Name;
		ULS.SendTraceTag(1633776180u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' unprovision started.", name);
		try
		{
			base.Unprovision(deleteData);
			if (deleteData && database != null)
			{
				database.Unprovision();
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1107539u, ULSCat.msoulscat_OSRV_Taxonomy, ex, "Failed to Unprovision.");
			throw;
		}
		ULS.SendTraceTag(1633776181u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' unprovision complete.", name);
	}

	public override void Delete()
	{
		string name = base.Name;
		ULS.SendTraceTag(1633776182u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' delete started.", name);
		try
		{
			base.Delete();
			if (database != null)
			{
				database.Delete();
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1107540u, ULSCat.msoulscat_OSRV_Taxonomy, ex, "Failed to Delete.");
			throw;
		}
		ULS.SendTraceTag(1633776183u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' delete complete.", name);
	}

	internal static bool GetBoolProperty(Hashtable hashTable, string propertyName, bool defaultValue)
	{
		bool result = defaultValue;
		if (hashTable.Contains(propertyName))
		{
			result = Convert.ToBoolean(hashTable[propertyName].ToString(), CultureInfo.InvariantCulture);
		}
		return result;
	}

	internal static void SetBoolProperty(Hashtable hashTable, string propertyName, bool value)
	{
		if (hashTable.Contains(propertyName))
		{
			hashTable[propertyName] = value;
		}
		else
		{
			hashTable.Add(propertyName, value);
		}
	}

	internal static string GetStringProperty(Hashtable hashTable, string propertyName, string defaultValue)
	{
		string result = defaultValue;
		if (hashTable.Contains(propertyName))
		{
			result = hashTable[propertyName].ToString();
		}
		return result;
	}

	internal static void SetStringProperty(Hashtable hashTable, string propertyName, string value)
	{
		if (hashTable.Contains(propertyName))
		{
			hashTable[propertyName] = value;
		}
		else
		{
			hashTable.Add(propertyName, value);
		}
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public void DeleteServiceSettings(Guid rawPartitionId)
	{
		DatabaseMapper.DeleteServiceSettings(rawPartitionId);
	}

	public void InitiateCacheFlush()
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TaxonomyMinDbTrainBasedFlight))
		{
			ULS.SendTraceTag(7382103u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication.InitiateCacheFlush is no longer supported.");
			throw new NotSupportedException();
		}
		DatabaseMapper.InitiateCacheFlush();
	}

	internal void AddChangeLogEventForCacheFlush()
	{
		DatabaseMapper.InitiateCacheFlushLocal();
	}

	internal void AddChangeLogEventForMovedPartition(Guid contentDatabaseId, Guid partitionId)
	{
		DatabaseMapper.AddChangeLogEventForMigratedPartition(contentDatabaseId, partitionId);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetServiceSettingsRoot")]
	public string GetServiceSettings(Guid rawPartitionId)
	{
		return DatabaseMapper.GetServiceSettings(rawPartitionId);
	}

	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetServiceSettingsRoot")]
	public string GetServiceApplicationSettings()
	{
		return DatabaseMapper.GetServiceApplicationSettings();
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "settingsXml", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "unpublishAllPackages", Type = ConstraintType.Required)]
	public void SetServiceSettings(Guid rawPartitionId, string settingsXml, bool unpublishAllPackages)
	{
		DatabaseMapper.SetServiceSettings(rawPartitionId, settingsXml, unpublishAllPackages);
	}

	public string GetServiceApplicationName()
	{
		return DatabaseMapper.GetServiceApplicationName();
	}

	public bool GetIsServiceApplicationPartitioned()
	{
		return DatabaseMapper.GetIsServiceApplicationPartitioned();
	}

	public bool GetIsServiceDataMapEnabled()
	{
		return DatabaseMapper.GetIsServiceDataMapEnabled();
	}

	[WebServiceConstraint(Parameter = "content", Type = ConstraintType.Required)]
	public void PublishPackage(byte[] packageContent)
	{
		DatabaseMapper.PublishPackage(packageContent);
	}

	[WebServiceConstraint(Parameter = "packageId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "packageId", Type = ConstraintType.SimpleTypeAsString, TypeName = "ContentTypeId")]
	[WebServiceConstraint(Parameter = "packageType", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public void UnpublishPackage(Guid rawPartitionId, string packageId, Guid packageType)
	{
		DatabaseMapper.UnpublishPackage(rawPartitionId, packageId, packageType);
	}

	[WebServiceConstraint(Parameter = "packageId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "packageId", Type = ConstraintType.SimpleTypeAsString, TypeName = "ContentTypeId")]
	[WebServiceConstraint(Parameter = "packageType", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public Stream DownloadPackage(Guid rawPartitionId, string packageId, Guid packageType)
	{
		return DatabaseMapper.DownloadPackage(rawPartitionId, packageId, packageType);
	}

	[WebServiceConstraint(Parameter = "lastUpdateTime", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public Stream GetUpdateInformation(Guid rawPartitionId, DateTime lastUpdateTime)
	{
		return DatabaseMapper.GetUpdateInformation(rawPartitionId, lastUpdateTime);
	}

	[WebServiceConstraint(Parameter = "message", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "objectName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "siteUrl", Type = ConstraintType.MaxLength, Value = 2000)]
	[WebServiceConstraint(Parameter = "siteUrl", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "status", Type = ConstraintType.Required)]
	public void UploadStatus(Guid rawPartitionId, string siteUrl, string objectName, SyndicationStatus status, string message)
	{
		DatabaseMapper.UploadStatus(rawPartitionId, siteUrl, objectName, status, message);
	}

	[WebServiceConstraint(Parameter = "endTime", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public void ClearApplicationLog(Guid rawPartitionId, DateTime endTime)
	{
		DatabaseMapper.ClearApplicationLog(rawPartitionId, endTime);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public Stream GetApplicationLog(Guid rawPartitionId)
	{
		return DatabaseMapper.GetApplicationLog(rawPartitionId);
	}

	[WebServiceConstraint(Parameter = "filePath", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public void ExportPartitionData(Guid rawPartitionId, string filePath)
	{
		DatabaseMapper.ExportPartitionData(rawPartitionId, filePath);
	}

	[WebServiceConstraint(Parameter = "folderPath", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "noCompression", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public void ExportPartitionData(Guid rawPartitionId, string folderPath, bool noCompression)
	{
		DatabaseMapper.ExportPartitionData(rawPartitionId, folderPath, noCompression);
	}

	[WebServiceConstraint(Parameter = "filePath", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "overwriteExistingData", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public void ImportPartitionData(Guid rawPartitionId, string filePath, bool overwriteExistingData)
	{
		DatabaseMapper.ImportPartitionData(rawPartitionId, filePath, overwriteExistingData);
	}

	[WebServiceConstraint(Parameter = "noCompression", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "overwriteExistingData", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "path", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public void ImportPartitionData(Guid rawPartitionId, string path, bool overwriteExistingData, bool noCompression)
	{
		DatabaseMapper.ImportPartitionData(rawPartitionId, path, overwriteExistingData, noCompression);
	}

	[WebServiceConstraint(Parameter = "contentDatabaseId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "noCompression", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "overwriteExistingData", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "path", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public void ImportPartitionDataToDatabase(Guid contentDatabaseId, Guid rawPartitionId, string path, bool overwriteExistingData, bool noCompression)
	{
		DatabaseMapper.ImportPartitionDataToDatabase(contentDatabaseId, rawPartitionId, path, overwriteExistingData, noCompression);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public void ClearPartitionData(Guid rawPartitionId)
	{
		DatabaseMapper.ClearPartitionData(rawPartitionId);
	}

	[WebServiceConstraint(Parameter = "contentDatabaseId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public void ClearPartitionDataForDatabase(Guid contentDatabaseId, Guid rawPartitionId)
	{
		DatabaseMapper.ClearPartitionDataForDatabase(contentDatabaseId, rawPartitionId);
	}

	[WebServiceConstraint(Parameter = "rawPartitionIds", Type = ConstraintType.Required)]
	public List<Guid?> GetMappedDatabasesForPartitions(List<Guid> rawPartitionIds)
	{
		return DatabaseMapper.GetMappedDatabasesForPartitions(rawPartitionIds);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	public Guid GetMappedDatabaseForPartition(Guid rawPartitionId)
	{
		return DatabaseMapper.GetMappedDatabaseForPartition(rawPartitionId);
	}

	public List<Guid> GetAllMappedDatabases()
	{
		return DatabaseMapper.GetAllMappedDatabases();
	}

	[WebServiceConstraint(Parameter = "hashtagsTermsetDescription", Type = ConstraintType.MaxLength, Value = "1000")]
	[WebServiceConstraint(Parameter = "hashtagsTermsetDescription", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "hashtagsTermsetName", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "hashtagsTermsetName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "keywordsTermsetDescription", Type = ConstraintType.MaxLength, Value = "1000")]
	[WebServiceConstraint(Parameter = "keywordsTermsetDescription", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "keywordsTermsetName", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "keywordsTermsetName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "lcid", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "lcid", Type = ConstraintType.SimpleTypeAsString, TypeName = "LCID")]
	[WebServiceConstraint(Parameter = "orphanedTermsTermsetName", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "orphanedTermsTermsetName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "orphaneedTermsTermsetDescription", Type = ConstraintType.MaxLength, Value = "1000")]
	[WebServiceConstraint(Parameter = "orphaneedTermsTermsetDescription", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "systemGroupDescription", Type = ConstraintType.MaxLength, Value = "1000")]
	[WebServiceConstraint(Parameter = "systemGroupDescription", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "systemGroupName", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "systemGroupName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetSessionDataRoot")]
	public string GetSessionData(out Guid termStoreId, Guid rawPartitionId, int lcid, string systemGroupName, string systemGroupDescription, string keywordsTermsetName, string keywordsTermsetDescription, string orphanedTermsetName, string orphanedTermsetDescription, string hashtagsTermsetName, string hashtagsTermsetDescription)
	{
		return DatabaseMapper.GetSessionData(out termStoreId, rawPartitionId, lcid, systemGroupName, systemGroupDescription, keywordsTermsetName, keywordsTermsetDescription, orphanedTermsetName, orphanedTermsetDescription, hashtagsTermsetName, hashtagsTermsetDescription);
	}

	[WebServiceConstraint(Parameter = "hashtagsTermsetDescription", Type = ConstraintType.MaxLength, Value = "1000")]
	[WebServiceConstraint(Parameter = "hashtagsTermsetDescription", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "hashtagsTermsetName", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "hashtagsTermsetName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "keywordsTermsetDescription", Type = ConstraintType.MaxLength, Value = "1000")]
	[WebServiceConstraint(Parameter = "keywordsTermsetDescription", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "keywordsTermsetName", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "keywordsTermsetName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "lcid", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "lcid", Type = ConstraintType.SimpleTypeAsString, TypeName = "LCID")]
	[WebServiceConstraint(Parameter = "orphanedTermsTermsetName", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "orphanedTermsTermsetName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "orphaneedTermsTermsetDescription", Type = ConstraintType.MaxLength, Value = "1000")]
	[WebServiceConstraint(Parameter = "orphaneedTermsTermsetDescription", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "systemGroupDescription", Type = ConstraintType.MaxLength, Value = "1000")]
	[WebServiceConstraint(Parameter = "systemGroupDescription", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "systemGroupName", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "systemGroupName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetSessionDataRoot")]
	public string GetSessionData(Guid rawPartitionId, int lcid, string systemGroupName, string systemGroupDescription, string keywordsTermsetName, string keywordsTermsetDescription, string orphanedTermsetName, string orphanedTermsetDescription, string hashtagsTermsetName, string hashtagsTermsetDescription)
	{
		return DatabaseMapper.GetSessionData(rawPartitionId, lcid, systemGroupName, systemGroupDescription, keywordsTermsetName, keywordsTermsetDescription, orphanedTermsetName, orphanedTermsetDescription, hashtagsTermsetName, hashtagsTermsetDescription);
	}

	[WebServiceConstraint(Parameter = "groupGuid", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetGroupsRoot")]
	public string GetGroupByGuid(Guid rawPartitionId, Guid groupGuid)
	{
		return DatabaseMapper.GetGroupByGuid(rawPartitionId, groupGuid);
	}

	[WebServiceConstraint(Parameter = "groupIds", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetGroupsRoot")]
	public string GetGroups(Guid rawPartitionId, List<int> groupIds)
	{
		return DatabaseMapper.GetGroups(rawPartitionId, groupIds);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termGuid", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetTermRoot")]
	public string GetTerm(Guid rawPartitionId, Guid termGuid, int termSetId)
	{
		return DatabaseMapper.GetTerm(rawPartitionId, termGuid, termSetId);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termIds", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetTermRoot")]
	public string GetTerms(Guid rawPartitionId, ICollection<int> termIds)
	{
		return DatabaseMapper.GetTerms(rawPartitionId, termIds);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termGuids", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "SearchedTermsRootStandard")]
	public string GetTerms(Guid rawPartitionId, ICollection<Guid> termGuids)
	{
		return DatabaseMapper.GetTerms(rawPartitionId, termGuids);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetGuids", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetGroupsAndTermSetsRoot")]
	public string GetTermSets(Guid rawPartitionId, ICollection<Guid> termSetGuids)
	{
		return DatabaseMapper.GetTermSets(rawPartitionId, termSetGuids);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetIds", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetTermSetRoot")]
	public string GetTermSets(Guid rawPartitionId, ICollection<int> termSetIds)
	{
		return DatabaseMapper.GetTermSets(rawPartitionId, termSetIds);
	}

	[WebServiceConstraint(Parameter = "locale", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "parentTermId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetSortedChildTermIdsRoot")]
	public string GetSortedChildTermIds(Guid rawPartitionId, int termSetId, int parentTermId, int locale)
	{
		return DatabaseMapper.GetSortedChildTermIds(rawPartitionId, termSetId, parentTermId, locale);
	}

	[WebServiceConstraint(Parameter = "includeDeprecated", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "limitMembership", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetGuid", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetTermRoot")]
	public string GetTermSetWithAllTerms(Guid rawPartitionId, Guid termSetGuid, bool includeDeprecated, bool limitMembership)
	{
		return DatabaseMapper.GetTermSetWithAllTerms(rawPartitionId, termSetGuid, includeDeprecated, limitMembership);
	}

	[WebServiceConstraint(Parameter = "includeDeprecated", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetGuid", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetTermRoot")]
	public string GetTermSetWithAllTerms(Guid rawPartitionId, Guid termSetGuid, bool includeDeprecated)
	{
		return DatabaseMapper.GetTermSetWithAllTerms(rawPartitionId, termSetGuid, includeDeprecated);
	}

	[WebServiceConstraint(Parameter = "contentDatabaseId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "includeDeprecated", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetGuid", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetTermRoot")]
	public string GetTermSetWithAllTermsForDatabase(Guid contentDatabaseId, Guid termSetGuid, bool includeDeprecated, bool limitMembership)
	{
		return DatabaseMapper.GetTermSetWithAllTermsForDatabase(contentDatabaseId, termSetGuid, includeDeprecated, limitMembership);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetTermRoot")]
	public string GetDescendentTerms(Guid rawPartitionId, int termSetId, int termId)
	{
		return DatabaseMapper.GetDescendentTerms(rawPartitionId, termSetId, termId);
	}

	[WebServiceConstraint(Parameter = "sinceTime", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "webAppId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangesForListSyncRoot")]
	public string GetChangesForListSync(DateTime sinceTime, Guid webAppId)
	{
		return DatabaseMapper.GetChangesForListSync(sinceTime, webAppId);
	}

	[WebServiceConstraint(Parameter = "contentDatabaseId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "sinceTime", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "webAppId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangesForListSyncRoot")]
	public string GetChangesForListSyncForDatabase(Guid contentDatabaseId, DateTime sinceTime, Guid webAppId)
	{
		return DatabaseMapper.GetChangesForListSyncForDatabase(contentDatabaseId, sinceTime, webAppId);
	}

	[WebServiceConstraint(Parameter = "sinceTime", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangesForFullListSyncRoot")]
	public string GetChangesForFullListSync(DateTime sinceTime)
	{
		return DatabaseMapper.GetChangesForFullListSync(sinceTime);
	}

	[WebServiceConstraint(Parameter = "contentDatabaseId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "sinceTime", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangesForFullListSyncForDatabaseRoot")]
	public string GetChangesForFullListSyncForDatabase(Guid contentDatabaseId, DateTime sinceTime)
	{
		return DatabaseMapper.GetChangesForFullListSyncForDatabase(contentDatabaseId, sinceTime);
	}

	[WebServiceConstraint(Parameter = "sinceTime", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangesRoot")]
	public string GetChanges(Guid? rawPartitionId, DateTime sinceTime, int? groupId, int? termSetId, ChangedItemType? changedItemType, ChangedOperationType? changedOperationType)
	{
		return DatabaseMapper.GetChanges(rawPartitionId, sinceTime, groupId, termSetId, changedItemType, changedOperationType);
	}

	[WebServiceConstraint(Parameter = "sinceTime", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangesRoot")]
	public string GetChanges(Guid? rawPartitionId, DateTime sinceTime, int? groupId, int? termSetId, ChangedItemType? changedItemType, ChangedOperationType? changedOperationType, bool? enforceUpdate)
	{
		return DatabaseMapper.GetChanges(rawPartitionId, sinceTime, groupId, termSetId, changedItemType, changedOperationType, enforceUpdate);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "sinceTimeAgo", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangesRoot")]
	public string GetChangesOverInterval(Guid rawPartitionId, TimeSpan sinceTimeAgo)
	{
		return DatabaseMapper.GetChangesOverInterval(rawPartitionId, sinceTimeAgo);
	}

	[WebServiceConstraint(Parameter = "contentDatabaseId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "sinceTime", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangesRoot")]
	public string GetChangesForDatabase(Guid contentDatabaseId, DateTime sinceTime, int? groupId, int? termSetId, ChangedItemType? changedItemType, ChangedOperationType? changedOperationType, bool? enforceUpdate)
	{
		return DatabaseMapper.GetChangesForDatabase(contentDatabaseId, sinceTime, groupId, termSetId, changedItemType, changedOperationType, enforceUpdate);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangeTimeRoot")]
	public string GetChangeTime(Guid rawPartitionId, Guid? groupGuid, Guid? termSetGuid)
	{
		return DatabaseMapper.GetChangeTime(rawPartitionId, groupGuid, termSetGuid);
	}

	[WebServiceConstraint(Parameter = "contentDatabaseId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangeTimeRoot")]
	public string GetChangeTimeForDatabase(Guid contentDatabaseId, Guid? groupGuid, Guid? termSetGuid)
	{
		return DatabaseMapper.GetChangeTimeForDatabase(contentDatabaseId, groupGuid, termSetGuid);
	}

	[WebServiceConstraint(Parameter = "sinceTime", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangedTermSetsRoot")]
	public string GetChangedTermSets(DateTime sinceTime, string propertyName, string propertyValue)
	{
		return DatabaseMapper.GetChangedTermSets(sinceTime, propertyName, propertyValue);
	}

	[WebServiceConstraint(Parameter = "contentDatabaseId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "sinceTime", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetChangedTermSetsRoot")]
	public string GetChangedTermSetsForDatabase(Guid contentDatabaseId, DateTime sinceTime, string propertyName, string propertyValue)
	{
		return DatabaseMapper.GetChangedTermSetsForDatabase(contentDatabaseId, sinceTime, propertyName, propertyValue);
	}

	[WebServiceConstraint(Parameter = "defaultLabelOnly", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "getAllLocalTermSets", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "getFullPath", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "includeIdPath", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "isOptimized", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "label", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "label", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "resultCollectionSize", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "stringMatchOption", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "SearchedTermsRoot")]
	public string SearchTermByLabel(Guid rawPartitionId, int? termSetId, int? anchorId, string label, int? lcid, bool defaultLabelOnly, bool includeIdPath, StringMatchOption stringMatchOption, int resultCollectionSize, bool getFullPath, int? defaultLcid, bool isOptimized, bool getAllLocalTermSets, int? siteGroupId)
	{
		return DatabaseMapper.SearchTermByLabel(rawPartitionId, termSetId, anchorId, label, lcid, defaultLabelOnly, includeIdPath, stringMatchOption, resultCollectionSize, getFullPath, defaultLcid, isOptimized, getAllLocalTermSets, siteGroupId);
	}

	[WebServiceConstraint(Parameter = "lcid", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetName", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "termSetName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetGroupsAndTermSetsRoot")]
	public string SearchTermSetByName(Guid rawPartitionId, string termSetName, int lcid)
	{
		return DatabaseMapper.SearchTermSetByName(rawPartitionId, termSetName, lcid);
	}

	[WebServiceConstraint(Parameter = "propertyName", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "propertyName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "propertyValue", Type = ConstraintType.MaxLength, Value = "10240")]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "resultCollectionSize", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetGroupsAndTermSetsRoot")]
	public string SearchTermSetsByProperty(Guid rawPartitionId, int? groupId, string propertyName, string propertyValue, StringMatchOption stringMatchOption, int resultCollectionSize)
	{
		return DatabaseMapper.SearchTermSetsByProperty(rawPartitionId, groupId, propertyName, propertyValue, stringMatchOption, resultCollectionSize);
	}

	[WebServiceConstraint(Parameter = "partitionId")]
	[WebServiceConstraint(Parameter = "propertyName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "propertyValue", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "resultSize", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "startId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "SearchAllTermSetsByPropertyRoot")]
	public string SearchAllTermSetsByProperty(string propertyName, string propertyValue, int resultSize, int startId, Guid? partitionId)
	{
		return DatabaseMapper.SearchAllTermSetsByProperty(propertyName, propertyValue, resultSize, startId, partitionId);
	}

	[WebServiceConstraint(Parameter = "labels", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "GetGroupsAndTermSetsRoot")]
	public string GetTermSetsByLabel(Guid rawPartitionId, string[] labels, int? lcid)
	{
		return DatabaseMapper.GetTermSetsByLabel(rawPartitionId, labels, lcid);
	}

	[WebServiceConstraint(Parameter = "propertyName", Type = ConstraintType.MaxLength, Value = "255")]
	[WebServiceConstraint(Parameter = "propertyName", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "propertyValue", Type = ConstraintType.MaxLength, Value = "10240")]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "resultCollectionSize", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "stringMatchOption", Type = ConstraintType.Required)]
	[WebServiceConstraint(Type = ConstraintType.ComplexTypeAsString, TypeName = "SearchedTermsRoot")]
	public string SearchTermByProperty(Guid rawPartitionId, int? termSetId, string propertyName, string propertyValue, StringMatchOption stringMatchOption, int resultCollectionSize)
	{
		return DatabaseMapper.SearchTermByProperty(rawPartitionId, termSetId, propertyName, propertyValue, stringMatchOption, resultCollectionSize);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetIdMappings", Type = ConstraintType.Required)]
	public string GetSitesContainingTerms(Guid rawPartitionId, Dictionary<Guid, List<Guid>> termSetIdMappings)
	{
		return DatabaseMapper.GetSitesContainingTerms(rawPartitionId, termSetIdMappings);
	}

	[WebServiceConstraint(Parameter = "data", Type = ConstraintType.ComplexTypeAsString, TypeName = "WriteRoot")]
	[WebServiceConstraint(Parameter = "data", Type = ConstraintType.Required)]
	public void Write(string data)
	{
		DatabaseMapper.Write(data);
	}

	[WebServiceConstraint(Parameter = "contentDatabaseId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "siteId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "webAppId", Type = ConstraintType.Required)]
	public void WriteUsedTerm(Guid rawPartitionId, Guid webAppId, Guid contentDatabaseId, Guid siteId, Guid termSetId, Guid termId)
	{
		DatabaseMapper.WriteUsedTerm(rawPartitionId, webAppId, contentDatabaseId, siteId, termSetId, termId);
	}

	[WebServiceConstraint(Parameter = "contentDatabaseId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "siteId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termIds", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetIds", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "webAppId", Type = ConstraintType.Required)]
	public void WriteUsedTerms(Guid rawPartitionId, Guid webAppId, Guid contentDatabaseId, Guid siteId, List<Guid> termSetIds, List<Guid> termIds)
	{
		DatabaseMapper.WriteUsedTerms(rawPartitionId, webAppId, contentDatabaseId, siteId, termSetIds, termIds);
	}

	[WebServiceConstraint(Parameter = "contentDatabaseId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "siteId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "webAppId", Type = ConstraintType.Required)]
	public void WriteClearUsedTerms(Guid rawPartitionId, Guid webAppId, Guid contentDatabaseId, Guid siteId)
	{
		DatabaseMapper.WriteClearUsedTerms(rawPartitionId, webAppId, contentDatabaseId, siteId);
	}

	[WebServiceConstraint(Parameter = "rawPartitionId", Type = ConstraintType.Required)]
	[WebServiceConstraint(Parameter = "termSetId", Type = ConstraintType.Required)]
	public void RemoveUsedTermSet(Guid rawPartitionId, Guid termSetId)
	{
		DatabaseMapper.RemoveUsedTermSet(rawPartitionId, termSetId);
	}

	public void CleanUpECMChangeLog()
	{
		DatabaseMapper.CleanUpECMChangeLog();
	}

	public void CleanUpECMChangeLogForDatabase(Guid contentDatabaseId)
	{
		DatabaseMapper.CleanUpECMChangeLogForDatabase(contentDatabaseId);
	}

	void ITaxonomyDatabaseMapperContext.CheckPermission(SPIisWebServiceApplicationRights requiredPermissions)
	{
		CheckPermission(requiredPermissions);
	}

	bool ITaxonomyDatabaseMapperContext.DoesUserHavePermissions(SPIisWebServiceApplicationRights requiredPermissions)
	{
		return DoesUserHavePermissions(requiredPermissions);
	}

	Guid ITaxonomyDatabaseMapperContext.ResolvePartitionId(Guid rawPartitionId)
	{
		return ResolvePartitionId(rawPartitionId);
	}

	internal static MetadataWebServiceApplication Create(string name, MetadataWebService service, SPDatabaseParameters databaseParameters, SPIisWebServiceApplicationPool applicationPool)
	{
		return Create(name, service, databaseParameters, applicationPool, fDeferUpgradeActions: false);
	}

	internal static MetadataWebServiceApplication Create(string name, MetadataWebService service, SPDatabaseParameters databaseParameters, SPIisWebServiceApplicationPool applicationPool, bool fDeferUpgradeActions)
	{
		ULS.SendTraceTag(1633776184u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' simple create started.", name);
		CommonUtilities.ConfirmNotNullOrEmpty(name, "name");
		CommonUtilities.ConfirmNotNull(service, "service");
		CommonUtilities.ConfirmNotNull(databaseParameters, "databaseParameters");
		if (!IsNameValid(name, out var errorMessage))
		{
			throw new SPException(errorMessage);
		}
		MetadataWebServiceDatabase metadataWebServiceDatabase = MetadataWebServiceDatabase.Create(databaseParameters);
		metadataWebServiceDatabase.ShouldDeferUpgradeActions = fDeferUpgradeActions;
		MetadataWebServiceApplication metadataWebServiceApplication = new MetadataWebServiceApplication(name, service, metadataWebServiceDatabase, applicationPool);
		metadataWebServiceApplication.IsPartitioned = false;
		metadataWebServiceApplication.Update();
		metadataWebServiceApplication.AddServiceEndpoint("http", SPIisWebServiceBindingType.Http);
		metadataWebServiceApplication.AddServiceEndpoint("https", SPIisWebServiceBindingType.Https);
		ULS.SendTraceTag(1633776185u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' simple create complete.", name);
		return metadataWebServiceApplication;
	}

	internal static MetadataWebServiceApplication Create(string sharedAppName, string databaseName, string databaseServer, string sqlAuthUserName, string sqlAuthPassword, string failoverServer, SPIisWebServiceApplicationPool applicationPool, string hubUriString, bool isErrorReportEnabled, bool isInDefaultAssociation, bool isPartitioned, int cacheCheckInterval, int maxChannelCache, bool forceProxyCreation)
	{
		return Create(sharedAppName, databaseName, databaseServer, sqlAuthUserName, sqlAuthPassword, failoverServer, applicationPool, hubUriString, isErrorReportEnabled, isInDefaultAssociation, isPartitioned, cacheCheckInterval, maxChannelCache, forceProxyCreation, fDeferUpgradeActions: false);
	}

	internal static MetadataWebServiceApplication Create(string sharedAppName, string databaseName, string databaseServer, string sqlAuthUserName, string sqlAuthPassword, string failoverServer, SPIisWebServiceApplicationPool applicationPool, string hubUriString, bool isErrorReportEnabled, bool isInDefaultAssociation, bool isPartitioned, int cacheCheckInterval, int maxChannelCache, bool forceProxyCreation, bool fDeferUpgradeActions)
	{
		ULS.SendTraceTag(1633776432u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' create started.", sharedAppName);
		if (!isPartitioned && !string.IsNullOrEmpty(hubUriString) && !CommonValidator.IsValidHubUrl(hubUriString))
		{
			throw new ArgumentException(Resources.GetFormattedString("ErrorInvalidHubUrl", hubUriString), "hubUriString");
		}
		MetadataWebService value = SPFarm.Local.Services.GetValue<MetadataWebService>();
		if (null == value)
		{
			throw new InvalidOperationException(Resources.GetString("ErrorMetadataServiceNotInstalled"));
		}
		SPDatabaseParameters databaseParameters = MetadataWebServiceDatabase.CreateDatabaseParameters(databaseName, databaseServer, sharedAppName, sqlAuthUserName, sqlAuthPassword);
		MetadataWebServiceApplication metadataWebServiceApplication = null;
		try
		{
			metadataWebServiceApplication = Create(sharedAppName, value, databaseParameters, applicationPool, fDeferUpgradeActions);
			metadataWebServiceApplication.IsPartitioned = isPartitioned;
			metadataWebServiceApplication.Update(ensure: true);
			metadataWebServiceApplication.Update(sharedAppName, databaseName, databaseServer, doSetAuthenticationMode: true, sqlAuthUserName, sqlAuthPassword, doSetFailoverServer: true, failoverServer, applicationPool, unpublishAllPackages: false, hubUriString, doSetErrorReport: true, isErrorReportEnabled, cacheCheckInterval, maxChannelCache, doProvision: true);
		}
		catch (Exception ex)
		{
			try
			{
				ULS.SendTraceTag(1667457848u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "MetadataWebServiceApplication '{0}' create failed. Exception: {1}", sharedAppName, ex.ToString());
				if (metadataWebServiceApplication != null)
				{
					metadataWebServiceApplication.Unprovision(deleteData: false);
					metadataWebServiceApplication.Delete();
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1667457849u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "MetadataWebServiceApplication attempt to delete incorrectly provisioned service application '{0}' failed . Exception: {1}", sharedAppName, ex2.ToString());
			}
			throw;
		}
		if (forceProxyCreation)
		{
			Uri hubUrl = null;
			bool isContentTypeSyndicationEnabled = false;
			if (!string.IsNullOrEmpty(hubUriString))
			{
				hubUrl = new Uri(hubUriString);
				isContentTypeSyndicationEnabled = true;
			}
			MetadataWebServiceApplicationProxy.CreateProxy(metadataWebServiceApplication.Uri, metadataWebServiceApplication.Name, isDefaultKeywordTaxonomy: false, isDefaultSiteCollectionTaxonomy: false, isContentTypeSyndicationEnabled, hubUrl, isContentTypePushdownEnabled: true, isInDefaultAssociation, isPartitioned);
		}
		if (!isPartitioned)
		{
			string currentUserName = CommonUtilities.GetCurrentUserName();
			SPAcl<TaxonomyRights> sPAcl = new SPAcl<TaxonomyRights>();
			SPAce<TaxonomyRights> sPAce = sPAcl.Add(currentUserName, TaxonomyRights.ManageTermStore | TaxonomyRights.TermStoreAdministrator, TaxonomyRights.None);
			TaxonomyDatabaseAdapter legacyDatabaseAdapter = metadataWebServiceApplication.DatabaseMapper.LegacyDatabaseAdapter;
			legacyDatabaseAdapter.WritePermission(SPServiceApplicationUtilities.DefaultPartitionId, 0, sPAce.PrincipalName, sPAce.DisplayName, sPAce.GrantRightsMask);
			ULS.SendTraceTag(1718052401u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Added {0} as a term store admin in MetadataWebServiceApplication '{1}'.", currentUserName, sharedAppName);
		}
		ULS.SendTraceTag(1633776433u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' create complete.", sharedAppName);
		return metadataWebServiceApplication;
	}

	internal static bool IsNameValid(string sharedAppName, out string errorMessage)
	{
		bool flag = true;
		errorMessage = string.Empty;
		char[] anyOf = new char[3] { ',', ':', '=' };
		if (sharedAppName.IndexOfAny(anyOf, 0) >= 0)
		{
			flag = false;
			errorMessage = Resources.GetFormattedString("ErrorInvalidCharsInSharedApplicationName");
		}
		if (flag)
		{
			List<MetadataWebServiceApplication> applications = GetApplications();
			foreach (MetadataWebServiceApplication item in applications)
			{
				if (item.Name.Equals(sharedAppName, StringComparison.OrdinalIgnoreCase))
				{
					flag = false;
					errorMessage = Resources.GetFormattedString("ErrorDuplicateSharedApplicationName");
					break;
				}
			}
		}
		return flag;
	}

	internal static MetadataWebServiceApplication GetApplicationById(Guid applicationId)
	{
		MetadataWebServiceApplication result = null;
		MetadataWebService value = SPFarm.Local.Services.GetValue<MetadataWebService>();
		if (value != null)
		{
			result = value.Applications.GetValue<MetadataWebServiceApplication>(applicationId);
		}
		else
		{
			ULS.SendTraceTag(895841126u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Metadata service is not installed.");
		}
		return result;
	}

	internal static MetadataWebServiceApplication GetApplicationByName(string applicationName)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(applicationName, "applicationName");
		MetadataWebService value = SPFarm.Local.Services.GetValue<MetadataWebService>();
		MetadataWebServiceApplication result = null;
		if (value != null)
		{
			result = value.Applications.GetValue<MetadataWebServiceApplication>(applicationName);
		}
		else
		{
			ULS.SendTraceTag(895841127u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Metadata service is not installed.");
		}
		return result;
	}

	internal static MetadataWebServiceApplication GetApplicationByIdOrName(string idOrName)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(idOrName, "idOrName");
		MetadataWebServiceApplication metadataWebServiceApplication = null;
		try
		{
			Guid applicationId = new Guid(idOrName);
			return GetApplicationById(applicationId);
		}
		catch (FormatException)
		{
			return GetApplicationByName(idOrName);
		}
	}

	internal void Update(string sharedAppName, string databaseName, string databaseServer, bool doSetAuthenticationMode, string sqlAuthUserName, string sqlAuthPassword, bool doSetFailoverServer, string failoverServer, SPIisWebServiceApplicationPool applicationPool, bool unpublishAllPackages, string hubUri, bool doSetErrorReport, bool isErrorReportEnabled, int cacheCheckInterval, int maxChannelCache)
	{
		Update(sharedAppName, databaseName, databaseServer, doSetAuthenticationMode, sqlAuthUserName, sqlAuthPassword, doSetFailoverServer, failoverServer, applicationPool, unpublishAllPackages, hubUri, doSetErrorReport, isErrorReportEnabled, cacheCheckInterval, maxChannelCache, doProvision: false);
	}

	private void Update(string sharedAppName, string databaseName, string databaseServer, bool doSetAuthenticationMode, string sqlAuthUserName, string sqlAuthPassword, bool doSetFailoverServer, string failoverServer, SPIisWebServiceApplicationPool applicationPool, bool unpublishAllPackages, string hubUri, bool doSetErrorReport, bool isErrorReportEnabled, int cacheCheckInterval, int maxChannelCache, bool doProvision)
	{
		UpdateDatabaseSettings(databaseName, databaseServer, doSetAuthenticationMode, sqlAuthUserName, sqlAuthPassword, doSetFailoverServer, failoverServer, cacheCheckInterval, maxChannelCache, out var oldDatabase);
		UpdateData(sharedAppName, applicationPool, unpublishAllPackages, hubUri, doSetErrorReport, isErrorReportEnabled, doProvision);
		if (oldDatabase != null)
		{
			ULS.SendTraceTag(2171720u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "The old database persisted object {0} is being deleted", oldDatabase.Name);
			oldDatabase.Delete();
		}
	}

	private void UpdateDatabaseSettings(string databaseName, string databaseServer, bool doSetAuthenticationMode, string sqlAuthUserName, string sqlAuthPassword, bool doSetFailoverServer, string failoverServer, int cacheCheckInterval, int maxChannelCache, out MetadataWebServiceDatabase oldDatabase)
	{
		ULS.SendTraceTag(804617u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "MetadataWebServiceApplication database '{0}' settings update started.", databaseName);
		bool flag = false;
		bool flag2 = false;
		oldDatabase = null;
		string text = null;
		string text2 = null;
		if (!string.IsNullOrEmpty(databaseName) || !string.IsNullOrEmpty(databaseServer))
		{
			text = (string.IsNullOrEmpty(databaseName) ? DatabaseName : databaseName);
			text2 = (string.IsNullOrEmpty(databaseServer) ? DatabaseServer : databaseServer);
			if (!string.Equals(DatabaseName, text, StringComparison.OrdinalIgnoreCase) || !string.Equals(DatabaseServer, text2, StringComparison.OrdinalIgnoreCase))
			{
				SPDatabaseParameters sPDatabaseParameters = null;
				if (doSetAuthenticationMode)
				{
					sPDatabaseParameters = MetadataWebServiceDatabase.CreateDatabaseParameters(databaseName, databaseServer, base.Name, sqlAuthUserName, sqlAuthPassword);
					flag2 = true;
				}
				else
				{
					sPDatabaseParameters = MetadataWebServiceDatabase.CreateDatabaseParameters(databaseName, databaseServer, base.Name);
				}
				MetadataWebServiceDatabase metadataWebServiceDatabase = MetadataWebServiceDatabase.Create(sPDatabaseParameters);
				oldDatabase = database;
				database = metadataWebServiceDatabase;
				flag = true;
				DatabaseMapper.RefreshLocalData();
			}
		}
		if (flag)
		{
			SetDatabase(cacheCheckInterval, maxChannelCache);
		}
		bool flag3 = false;
		if (doSetAuthenticationMode && !flag2)
		{
			Database.SetAuthenticationMode(sqlAuthUserName, sqlAuthPassword);
			flag3 = true;
		}
		if (doSetFailoverServer)
		{
			if (failoverServer == null)
			{
				failoverServer = string.Empty;
			}
			if (!string.Equals(FailoverServer, failoverServer, StringComparison.OrdinalIgnoreCase))
			{
				Database.AddFailoverServiceInstance(failoverServer);
				flag3 = true;
			}
		}
		if (flag3)
		{
			Database.Update();
		}
		ULS.SendTraceTag(804618u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "MetadataWebServiceApplication database '{0}' settings update ended.", databaseName);
	}

	private void UpdateData(string sharedAppName, SPIisWebServiceApplicationPool applicationPool, bool unpublishAllPackages, string hubUri, bool doSetErrorReport, bool isErrorReportEnabled, bool doProvision)
	{
		ULS.SendTraceTag(1633776434u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' property update started.", sharedAppName);
		if (!string.IsNullOrEmpty(sharedAppName) && !string.Equals(base.Name, sharedAppName, StringComparison.Ordinal))
		{
			base.Name = sharedAppName;
		}
		if (applicationPool != null && applicationPool != ApplicationPool)
		{
			ApplicationPool = applicationPool;
		}
		Update();
		if (doProvision)
		{
			Provision();
		}
		if (!IsPartitioned && (doSetErrorReport || !string.IsNullOrEmpty(hubUri)))
		{
			bool flag = false;
			flag = ((!doSetErrorReport) ? DatabaseMapper.GetIsSyndicationErrorReportEnabledLocal(SPServiceApplicationUtilities.DefaultPartitionId) : isErrorReportEnabled);
			bool isSearchNotified = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TaxonomyDeterministicSearchTermSetProvisioning) && (DatabaseMapper.GetPartitionSettingsLocal(SPServiceApplicationUtilities.DefaultPartitionId)?.isSearchNotified ?? false);
			DatabaseMapper.SetServiceSettingsLocal(SPServiceApplicationUtilities.DefaultPartitionId, PartitionSettings.GenerateServiceSettingsXml(hubUri, flag, isSearchNotified), unpublishAllPackages);
		}
		ULS.SendTraceTag(1633776435u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' property update complete.", sharedAppName);
	}

	internal void UpdatePermissions(string administratorsList, string fullTermStoreUsersList, string readMostlyTermStoreUsersList, string readOnlyTermStoreUsersList)
	{
		ULS.SendTraceTag(1667458096u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "UpdatePermissions on service app: '{0}' started.", base.Name);
		SPIisWebServiceApplicationSecurity accessControl = GetAccessControl();
		accessControl.PurgeAccessRules();
		SPCentralAdministrationSecurity administrationAccessControl = GetAdministrationAccessControl();
		administrationAccessControl.PurgeAccessRules();
		UpdatePermissions(administrationAccessControl, administratorsList, SPCentralAdministrationRights.FullControl, ulong.MaxValue);
		UpdatePermissions(accessControl, fullTermStoreUsersList, (SPIisWebServiceApplicationRights)28672uL, 28672uL);
		UpdatePermissions(accessControl, readMostlyTermStoreUsersList, (SPIisWebServiceApplicationRights)12288uL, 12288uL);
		UpdatePermissions(accessControl, readOnlyTermStoreUsersList, (SPIisWebServiceApplicationRights)4096uL, 4096uL);
		SetAccessControl(accessControl);
		SetAdministrationAccessControl(administrationAccessControl);
		ULS.SendTraceTag(1667458097u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "UpdatePermissions on service app: '{0}' completed successfully.", base.Name);
	}

	internal static List<MetadataWebServiceApplication> GetApplications()
	{
		MetadataWebService value = SPFarm.Local.Services.GetValue<MetadataWebService>();
		List<MetadataWebServiceApplication> list = new List<MetadataWebServiceApplication>();
		if (value != null)
		{
			foreach (SPServiceApplication application in value.Applications)
			{
				MetadataWebServiceApplication metadataWebServiceApplication = application as MetadataWebServiceApplication;
				if (metadataWebServiceApplication != null)
				{
					list.Add(metadataWebServiceApplication);
				}
			}
		}
		return list;
	}

	public void SetSearchNotified(Guid rawPartitionId, bool isSearchNotified)
	{
		DatabaseMapper.SetSearchNotified(rawPartitionId, isSearchNotified);
	}

	public void SetReadOnlyMode(Guid rawPartitionId, bool isReadOnly)
	{
		DatabaseMapper.SetReadOnlyMode(rawPartitionId, isReadOnly);
	}

	public bool GetReadOnlyMode(Guid rawPartitionId)
	{
		return bool.Parse(DatabaseMapper.GetReadOnlyMode(rawPartitionId));
	}

	protected override void OnProcessIdentityChanged(SecurityIdentifier processSecurityIdentifier)
	{
		ULS.SendTraceTag(1633776436u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' OnProcessIdentityChanged started.  Ensure new SID has permissions.", base.Name);
		CommonUtilities.ConfirmNotNull(processSecurityIdentifier, "processSecurityIdentifier");
		string value = processSecurityIdentifier.Translate(typeof(NTAccount)).Value;
		ULS.SendTraceTag(1633776437u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' application pool account to be set: {1}.", base.Name, value);
		database.EnsureApplicationAccess(value);
		base.OnProcessIdentityChanged(processSecurityIdentifier);
		ULS.SendTraceTag(1633776438u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "MetadataWebServiceApplication '{0}' OnProcessIdentityChanged completed.  New SID has been given permissions.", base.Name);
	}

	private void CheckPermission(SPIisWebServiceApplicationRights requiredPermissions)
	{
		if (!DoesUserHavePermissions(requiredPermissions))
		{
			throw new UnauthorizedAccessException("AccessDeniedEx:" + Resources.GetString("ErrorInsufficientPermissions"));
		}
	}

	private bool DoesUserHavePermissions(SPIisWebServiceApplicationRights requiredPermissions)
	{
		bool flag = CheckAccess(requiredPermissions);
		if (!flag)
		{
			ULS.SendTraceTag(1718052402u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Permission check failed for WFE web app user: permission check: '{0}' term store: '{1}'.", requiredPermissions.ToString("X"), base.Name);
		}
		return flag;
	}

	private void SetDatabase(int cacheCheckInterval, int maxChannelCache)
	{
		database.Update();
		database.cacheCheckInterval = cacheCheckInterval;
		database.maxChannelCache = maxChannelCache;
		database.Provision();
		AddChangeLogEventForCacheFlush();
		if (ApplicationPool != null)
		{
			string value = ApplicationPool.GetSecurityIdentifier().Translate(typeof(NTAccount)).Value;
			database.EnsureApplicationAccess(value);
		}
		else
		{
			ULS.SendTraceTag(1651928884u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "MetadataWebServiceApplication.SetDatabase() skipped updating database permissions because ApplicationPool was null.");
		}
	}

	private void UpdatePermissions<TRightsEnum>(SPAclSecurity<TRightsEnum> appSecurity, string delimitedUsers, TRightsEnum permissions, ulong permissionsUlong) where TRightsEnum : struct
	{
		string name = base.Name;
		if (!string.IsNullOrEmpty(delimitedUsers))
		{
			string[] array = delimitedUsers.Split(',');
			for (int i = 0; i < array.Length; i = checked(i + 1))
			{
				appSecurity.SetAccessRule(new SPAclAccessRule<TRightsEnum>(new NTAccount(array[i]), permissions));
				ULS.SendTraceTag(1667458099u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "UpdatePermissions: service app: '{0}' user: '{1}' permission: '{2}'.", name, array[i], permissionsUlong.ToString("X", CultureInfo.InvariantCulture));
			}
		}
	}

	internal Guid ResolvePartitionId(Guid rawPartitionId)
	{
		return SPServiceApplicationUtilities.ResolvePartitionId(this, rawPartitionId);
	}
}
