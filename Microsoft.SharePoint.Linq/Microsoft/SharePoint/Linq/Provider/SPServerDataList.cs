using System;
using System.Collections.Generic;
using System.Linq;

namespace Microsoft.SharePoint.Linq.Provider;

internal class SPServerDataList : SPDataList
{
	private IEnumerable<SPDataField> fields;

	private IEnumerable<SPDataContentType> contentTypes;

	private string name;

	public SPList List { get; private set; }

	public override IEnumerable<SPDataField> Fields
	{
		get
		{
			if (fields == null)
			{
				fields = List.Fields.AsEnumerable<SPField>().Select((Func<SPField, SPDataField>)((SPField f) => new SPServerDataField(f))).ToArray();
			}
			return fields;
		}
	}

	public override bool Hidden => List.Hidden;

	public override bool IsVirtual => null != List.DataSource;

	public override bool EnableAttachments => List.EnableAttachments;

	public override string Description => List.Description;

	public override Guid Id => List.ID;

	public override bool IsUserInfoList => SPListTemplateType.UserInformation == List.BaseTemplate;

	public override string ServerRelativeUrl => List.RootFolder.ServerRelativeUrl;

	public override IEnumerable<SPDataContentType> ContentTypes
	{
		get
		{
			if (contentTypes == null)
			{
				contentTypes = List.ContentTypes.AsEnumerable<SPContentType>().Select((Func<SPContentType, SPDataContentType>)((SPContentType c) => new SPServerDataContentType(c))).ToArray();
			}
			return contentTypes;
		}
	}

	public override string Name => name;

	public override SPDataBaseType BaseType => List.BaseType switch
	{
		SPBaseType.DiscussionBoard => SPDataBaseType.DiscussionBoard, 
		SPBaseType.DocumentLibrary => SPDataBaseType.DocumentLibrary, 
		SPBaseType.GenericList => SPDataBaseType.GenericList, 
		SPBaseType.Issue => SPDataBaseType.Issue, 
		SPBaseType.Survey => SPDataBaseType.Survey, 
		SPBaseType.Unused => SPDataBaseType.Unused, 
		_ => SPDataBaseType.UnspecifiedBaseType, 
	};

	public SPServerDataList(SPList list)
		: this(list, list.Title)
	{
	}

	public SPServerDataList(SPList list, string name)
	{
		List = list;
		this.name = name;
	}
}
