
/* create schema admin */
if not exists (
		select * from sys.schemas
		where name = 'admin')
	execute('create schema admin')
go

/* here be dragons ~~~~~`~^~^~*~~~~~ */
set ANSI_NULLS on
go
set QUOTED_IDENTIFIER on
go

/* drop table meta */
if exists (
		select * from sys.objects
		where object_id = object_id('admin.meta') and type = 'U')
	drop table admin.meta
go
/* create table meta */
create table admin.meta
(
	version int not null,
	role nvarchar(256),
	description nvarchar(max),
	keywordlastchanged datetime not null default getutcdate()
)
go
/* set current schema version */
insert into admin.meta values ( 1, null, null, getutcdate());
go

/* drop fk keyword -> searchsettinggroup */
if exists (
		select * from sys.foreign_keys
		where object_id = object_id('admin.FK_keyword_searchsettinggroup') and type = 'F')
	alter table admin.keyword drop constraint FK_keyword_searchsettinggroup
go
/* drop fk context -> searchsettinggroup */
if exists (
		select * from sys.foreign_keys
		where object_id = object_id('admin.FK_context_searchsettinggroup') and type = 'F')
	alter table admin.context drop constraint FK_context_searchsettinggroup
go
/* drop fk searchsetting -> searchsettinggroup */
if exists (
		select * from sys.foreign_keys
		where object_id = object_id('admin.FK_searchsetting_searchsettinggroup') and type = 'F')
	alter table admin.searchsetting drop constraint FK_searchsetting_searchsettinggroup
go
/* drop table searchsettinggroup */
if exists (
		select * from sys.objects
		where object_id = object_id('admin.searchsettinggroup') and type = 'U')
	drop table admin.searchsettinggroup
go
/* create table searchsettinggroup */
create table admin.searchsettinggroup
(
    id bigint identity not null
		constraint PK_searchsettinggroup primary key,
	name nvarchar(256),
	description nvarchar(max),
	lastchanged datetime not null default getutcdate(),
	unique (name),
)
go


/* drop fk searchsetting -> keyword */
if exists (
		select * from sys.foreign_keys
		where object_id = object_id('admin.FK_searchsetting_keyword') and type = 'F')
	alter table admin.searchsetting drop constraint FK_searchsetting_keyword
go
/* drop table keyword */
if exists (
		select * from sys.objects
		where object_id = object_id('admin.keyword') and type = 'U')
	drop table admin.keyword
go
/* create table keyword */
create table admin.keyword
(
	id bigint identity not null
		constraint PK_keyword primary key,
	term nvarchar(256) not null,
	definition nvarchar(max),
	lastchanged datetime not null default getutcdate(),
	searchsettinggroup bigint not null
		constraint FK_keyword_searchsettinggroup
		foreign key references admin.searchsettinggroup ( id )
		on delete cascade
)
go


/* drop fk searchsettingcontext -> context */
if exists (
		select * from sys.foreign_keys
		where object_id = object_id('admin.FK_searchsettingcontext_context') and type = 'F')
	alter table admin.searchsettingcontext drop constraint FK_searchsettingcontext_context
go
/* drop fk contextexpression -> context */
if exists (
		select * from sys.foreign_keys
		where object_id = object_id('admin.FK_contextexpression_context') and type = 'F')
	alter table admin.contextexpression drop constraint FK_contextexpression_context
go
/* drop table context */
if exists (
		select * from sys.objects
		where object_id = object_id('admin.context') and type = 'U')
	drop table admin.context
go
/* create table context */
create table admin.context
(
	id bigint identity not null
		constraint PK_context primary key,
	name nvarchar(256) not null,
	lastchanged datetime not null default getutcdate(),
	searchsettinggroup bigint not null
		constraint FK_context_searchsettinggroup
		foreign key references admin.searchsettinggroup ( id )
		on delete cascade,
	description nvarchar(max),
	unique (searchsettinggroup,name),
)
go

/* drop fk promoteditem -> searchsetting */
if exists (
		select * from sys.foreign_keys
		where object_id = object_id('admin.FK_promoteditem_searchsetting') and type = 'F')
	alter table admin.promoteditem drop constraint FK_promoteditem_searchsetting
go
/* drop fk searchsettingcontext -> searchsetting */
if exists (
		select * from sys.foreign_keys
		where object_id = object_id('admin.FK_searchsettingcontext_searchsetting') and type = 'F')
	alter table admin.searchsettingcontext drop constraint FK_searchsettingcontext_searchsetting
go
/* drop table searchsetting */
if exists (
		select * from sys.objects
		where object_id = object_id('admin.searchsetting') and type = 'U')
	drop table admin.searchsetting
go
/* create table searchsetting */
create table admin.searchsetting
(
	id bigint identity not null
		constraint PK_searchsetting primary key,
	keywordid bigint not null
		constraint FK_searchsetting_keyword
		foreign key references admin.keyword ( id )
		on delete cascade,
	searchsettinggroup bigint not null
		constraint FK_searchsetting_searchsettinggroup
		foreign key references admin.searchsettinggroup ( id )
		/*on delete cascade*/,
	name nvarchar(256) not null,
	description nvarchar(max),
	startdate datetime,
	enddate datetime,
	type tinyint not null,
	lastchanged datetime not null default getutcdate(),
	boostvalue int not null default 0,
	fcuri nvarchar(1024),
	fcteaser nvarchar(max),
	fcteasercontenttype nvarchar(256),
	fcposition smallint,
	synterm nvarchar(256),
	synonymtype tinyint,
/*	unique (searchsettinggroup, keywordid, name, type), */
)
go

/* drop table promoteditem */
if exists (
		select * from sys.objects
		where object_id = object_id('admin.promoteditem') and type = 'U')
	drop table admin.promoteditem
go
/* create table promoteditem */
create table admin.promoteditem
(
	id bigint identity not null
		constraint PK_promoteditem primary key,
	searchsettingid bigint not null
	
		constraint FK_promoteditem_searchsetting
		foreign key references admin.searchsetting ( id )
		on delete cascade,
	type tinyint not null,
	promotionspec nvarchar(2048) not null,
	lastchanged datetime not null default getutcdate(),
	unique (promotionspec,searchsettingid), 
)
go

/* drop table searchsettingcontext */
if exists (
		select * from sys.objects
		where object_id = object_id('admin.searchsettingcontext') and type = 'U')
	drop table admin.searchsettingcontext
go
/* create table searchsettingcontext */
create table admin.searchsettingcontext
(
	contextid bigint not null
		constraint FK_searchsettingcontext_context
		foreign key references admin.context ( id )
		on delete no action,
	searchsettingid bigint not null
		constraint FK_searchsettingcontext_searchsetting
		foreign key references admin.searchsetting ( id )
		on delete cascade,
	constraint PK_searchsettingcontext primary key
	(
		contextid,
		searchsettingid
	)
)
go


/* drop fk contextexpression -> contextexpression */
if exists (
		select * from sys.foreign_keys
		where object_id = object_id('admin.FK_contextexpression_contextexpression') and type = 'F')
	alter table admin.contextexpression drop constraint FK_contextexpression_contextexpression
go
/* drop table contextexpression */
if exists (
		select * from sys.objects
		where object_id = object_id('admin.contextexpression') and type = 'U')
	drop table admin.contextexpression
go
/* create table contextexpression */
create table admin.contextexpression
(
	id bigint identity not null
		constraint PK_contextexpression primary key,
	contextid bigint not null
		constraint FK_contextexpression_context
		foreign key references admin.context ( id )
		on delete cascade,
	type tinyint not null,
	parent bigint
		constraint FK_contextexpression_contextexpression
		foreign key references admin.contextexpression ( id )
		on delete no action,
	name nvarchar(256),
	value nvarchar(256),
)
go

create trigger TR_insert_expressionnode on admin.contextexpression
	for insert
	as
		begin
		   declare @inserttime datetime;
		   set @inserttime = getutcdate();
		   update cx set lastchanged = @inserttime
           from  admin.context cx inner join inserted i on cx.id = i.contextid
		end
go
create trigger TR_delete_expressionnode on admin.contextexpression
	for delete
	as
		begin
		   declare @deletetime datetime;
		   set @deletetime = getutcdate();
		   update cx set lastchanged = @deletetime
           from  admin.context cx inner join deleted d on cx.id = d.contextid
		end
go

/* create triggers to update last changed of search setting when attaching context */
create trigger TR_attach_searchsettingcontext on admin.searchsettingcontext
	for insert
	as
		begin
		   declare @inserttime datetime;
		   set @inserttime = getutcdate();
		   update ss set lastchanged = @inserttime
           from  admin.searchsetting ss inner join inserted i on ss.id = i.searchsettingid
		end
go
create trigger TR_detach_searchsettingcontext on admin.searchsettingcontext
	for delete
	as
		begin
		   declare @deletetime datetime;
		   declare @ssid bigint;
		   set @deletetime = getutcdate();
		   declare CurD cursor for select searchsettingid from deleted
           set @deletetime = getutcdate();
           open curD
           WHILE (@@FETCH_STATUS <> -1)
               BEGIN
                  Fetch Next From CurD into @ssid;
		          update admin.searchsetting set lastchanged = @deletetime where id = @ssid;
               END
           Close CurD     
		end
go

create trigger TR_update_searchsettinggroup ON admin.searchsettinggroup
   for update
   as
      begin
          update ssg set lastchanged = getutcdate()
          from  admin.searchsettinggroup ssg inner join inserted i on ssg.name = i.name
      end
go


/* If lastchanged is updated, this means it is set from another trigger */
create trigger TR_update_keyword ON admin.keyword
   for update
   as
      begin
          declare @updatetime datetime;
          if (NOT update(lastchanged)) begin				
		     set @updatetime = getutcdate();
             update kw set lastchanged = @updatetime
            from admin.keyword kw inner join inserted i on kw.id = i.id
          end
      end
go

/* When a promoted item is deleted, update the last modified field of 
   the search setting and the keyword */
create trigger TR_delete_promoteditem on admin.promoteditem
	for delete
	as begin
	      declare @deletetime datetime;
		  declare @kwid bigint;
		  declare @ssid bigint;
		  declare CurD cursor for select searchsettingid from deleted
          set @deletetime = getutcdate();
          open curD
          WHILE (@@FETCH_STATUS <> -1)
               BEGIN
                  Fetch Next From CurD into @ssid;
                  update admin.searchsetting set lastchanged = @deletetime where id = @ssid;
                  set @kwid = (select keywordid from admin.searchsetting ss where ss.id = @ssid);
                  update admin.keyword set lastchanged = @deletetime where id = @kwid;
               END
          Close CurD
		end
go	
/* When a promoted item is added or updated, update the last modified field of
   the item as well as for the search setting. The latter will cause an update of the 
   last update field of the keyword as well */
create trigger TR_insert_update_promoteditem ON admin.promoteditem
   for insert,update
   as
      begin
          declare @time datetime;
          set @time = getutcdate();
          update item set lastchanged = @time
          from  admin.promoteditem item inner join inserted i on item.id = i.id
          
          update ss set lastchanged = @time
          from  admin.searchsetting  ss inner join inserted i on ss.id = i.searchsettingid
      end
go



/* When a search setting is deleted, update the last modified field of the keyword */
create trigger TR_delete_searchsetting on admin.searchsetting
	for delete
	as begin
	      declare @deletetime datetime;
					set @deletetime = getutcdate();
          update kw set lastchanged = @deletetime
          from  admin.keyword kw inner join deleted d on kw.id = d.keywordid
		end	
go

/* When a search setting is inserted, update the last changed field of both the
search setting and the keyword */
create trigger TR_insert_searchsetting ON admin.searchsetting
   for insert 
   as
   begin
       declare @inserttime datetime;
	   set @inserttime = getutcdate();
       update kw set lastchanged = @inserttime
       from  admin.keyword kw inner join inserted i on kw.id = i.keywordid
          
	  update ss set lastchanged = @inserttime
      from  admin.searchsetting ss inner join inserted i on ss.id = i.id
      
   end
go   

/* Set last changed field of search setting and keyword when a search setting is updated. If the timestamp 
   is part of the update, use that. Otherwise use utctime  */
create trigger TR_update_searchsetting ON admin.searchsetting
   for update
   as
      begin
            declare @updatetime datetime;
            if (NOT update(lastchanged)) begin      
		       set @updatetime = getutcdate();
		    end 
		    else begin
		      set @updatetime = (select lastchanged from inserted)
		    end   
		    update ss set lastchanged = @updatetime
            from  admin.searchsetting ss inner join inserted i on ss.id = i.id
               
             update kw set lastchanged = @updatetime
             from  admin.keyword kw inner join inserted i on kw.id = i.keywordid   
     end
go      

create trigger TR_update_context ON admin.context
   for update
   as
      begin
          update c set lastchanged = getutcdate()
          from  admin.context c inner join inserted i on c.id = i.id
      end
go

create trigger TR_insert_no_keyword ON admin.searchsettinggroup
   for insert
   as begin
      insert into admin.keyword (term, searchsettinggroup)
      select '__no_keyword__', i.id
      from inserted as i
   end
go

/***************
Triggers that update the admin.meta keywordlastchanged field
***************/
create trigger TR_meta_keywordlastchanged_context ON admin.context
   for insert,update,delete
   as
      begin
          update admin.meta set keywordlastchanged = getutcdate()
      end
go

create trigger TR_meta_keywordlastchanged_contextexpression ON admin.contextexpression
   for insert,update,delete
   as
      begin
          update admin.meta set keywordlastchanged = getutcdate()
      end
go

create trigger TR_meta_keywordlastchanged_keyword ON admin.keyword
   for insert,update,delete
   as
      begin
          update admin.meta set keywordlastchanged = getutcdate()
      end
go

create trigger TR_meta_keywordlastchanged_promoteditem ON admin.promoteditem
   for insert,update,delete
   as
      begin
          update admin.meta set keywordlastchanged = getutcdate()
      end
go

create trigger TR_meta_keywordlastchanged_searchsetting ON admin.searchsetting
   for insert,update,delete
   as
      begin
          update admin.meta set keywordlastchanged = getutcdate()
      end
go

create trigger TR_meta_keywordlastchanged_searchsettingcontext ON admin.searchsettingcontext
   for insert,update,delete
   as
      begin
          update admin.meta set keywordlastchanged = getutcdate()
      end
go

create trigger TR_meta_keywordlastchanged_searchsettinggroup ON admin.searchsettinggroup
   for insert,update,delete
   as
      begin
          update admin.meta set keywordlastchanged = getutcdate()
      end
go

/***************
Dictionary store tables
***************/

/* drop fk dictionarystore -> storeentry*/
if exists (
		select * from sys.foreign_keys
		where object_id = object_id('admin.FK_dictionarystore_storeentry') and type = 'F')
	alter table admin.storeentry drop constraint FK_dictionarystore_storeentry
go

/* drop table dictionarystore */
if exists (
		select * from sys.objects
		where object_id = object_id('admin.dictionarystore') and type = 'U')
	drop table admin.dictionarystore
go

/* create table dictionarystore*/
create table admin.dictionaryStore
(
	name nvarchar(256) not null
		constraint PK_dictionarystore primary key,
	dirty bit not null,
	lastchanged datetime not null default getutcdate()
)
go

/* drop table storeentry*/
if exists (
		select * from sys.objects
		where object_id = object_id('admin.storeentry') and type = 'U')
	drop table admin.storeentry
go

/* set to allow for use of quotes to escape sql keywords ("key") */
set quoted_identifier on
go

/* create table storeentry */
create table admin.storeentry
(
	"key" nvarchar(256) not null,
	value nvarchar(256),
	storename nvarchar(256) not null
		constraint FK_dictionarystore_storeentry
		foreign key references admin.dictionarystore( name )
		on delete no action,
	constraint PK_storeentry primary key
	(
		"key",
		storename
	)
)
go


/***************
 Schema tables
***************/

go
/* drop fk managedproperties -> managedproperties */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_managedproperties_managedproperties]') AND parent_object_id = OBJECT_ID(N'[admin].[managedproperties]'))
ALTER TABLE [admin].[managedproperties] DROP CONSTRAINT [FK_managedproperties_managedproperties]

go
/* drop fk propsetcategorymappings -> categories */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_propsetcategorymappings_categories]') AND parent_object_id = OBJECT_ID(N'[admin].[propsetcategorymappings]'))
ALTER TABLE [admin].[propsetcategorymappings] DROP CONSTRAINT [FK_propsetcategorymappings_categories]

go
/* drop fk crawledpropertties -> categories */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_crawledproperties_propset]') AND parent_object_id = OBJECT_ID(N'[admin].[crawledproperties]'))
ALTER TABLE [admin].[crawledproperties] DROP CONSTRAINT [FK_crawledproperties_propset]

go
/* drop fk crawledpropertties -> managedproperties */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_crawledproperties_managedproperties]') AND parent_object_id = OBJECT_ID(N'[admin].[crawledproperties]'))
ALTER TABLE [admin].[crawledproperties] DROP CONSTRAINT [FK_crawledproperties_managedproperties]

go
/* drop fk fulltextindexmappings -> fulltextindexes */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_fulltextindexmappings_fulltextindexes]') AND parent_object_id = OBJECT_ID(N'[admin].[fulltextindexmappings]'))
ALTER TABLE [admin].[fulltextindexmappings] DROP CONSTRAINT [FK_fulltextindexmappings_fulltextindexes]

go
/* drop fk fulltextindexmappings -> managedproperties */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_fulltextindexmappings_managedproperties]') AND parent_object_id = OBJECT_ID(N'[admin].[fulltextindexmappings]'))
ALTER TABLE [admin].[fulltextindexmappings] DROP CONSTRAINT [FK_fulltextindexmappings_managedproperties]

go
/* drop fk refiners -> managedproperties */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_refiners_managedproperties]') AND parent_object_id = OBJECT_ID(N'[admin].[refiners]'))
ALTER TABLE [admin].[refiners] DROP CONSTRAINT [FK_refiners_managedproperties]

go
/* drop fk crawledpropertiesmappings -> crawledproperties */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_crawledpropertiesmappings_crawledproperties]') AND parent_object_id = OBJECT_ID(N'[admin].[crawledpropertiesmappings]'))
ALTER TABLE [admin].[crawledpropertiesmappings] DROP CONSTRAINT [FK_crawledpropertiesmappings_crawledproperties]

go
/* drop fk crawledpropertiesmappings -> managedproperties */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_crawledpropertiesmappings_managedproperties]') AND parent_object_id = OBJECT_ID(N'[admin].[crawledpropertiesmappings]'))
ALTER TABLE [admin].[crawledpropertiesmappings] DROP CONSTRAINT [FK_crawledpropertiesmappings_managedproperties]

go
/* drop fk fulltextindexrankcomponents -> fulltextindexes */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_fulltextindexrankcomponents_fulltextindexes]') AND parent_object_id = OBJECT_ID(N'[admin].[fulltextindexrankcomponents]'))
ALTER TABLE [admin].[fulltextindexrankcomponents] DROP CONSTRAINT [FK_fulltextindexrankcomponents_fulltextindexes]

go
/* drop fk fulltextindexrankcomponents -> rankprofiles */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_fulltextindexrankcomponents_rankprofiles]') AND parent_object_id = OBJECT_ID(N'[admin].[fulltextindexrankcomponents]'))
ALTER TABLE [admin].[fulltextindexrankcomponents] DROP CONSTRAINT [FK_fulltextindexrankcomponents_rankprofiles]

go
/* drop fk qualitycomponents -> managedproperties */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_qualitycomponents_managedproperties]') AND parent_object_id = OBJECT_ID(N'[admin].[qualitycomponents]'))
ALTER TABLE [admin].[qualitycomponents] DROP CONSTRAINT [FK_qualitycomponents_managedproperties]

go
/* drop fk qualitycomponents -> rankprofiles */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_qualitycomponents_rankprofiles]') AND parent_object_id = OBJECT_ID(N'[admin].[qualitycomponents]'))
ALTER TABLE [admin].[qualitycomponents] DROP CONSTRAINT [FK_qualitycomponents_rankprofiles]

go
/* drop fk managedpropertyboostcomponents -> managedproperties */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_managedpropertyboostcomponents_managedproperties]') AND parent_object_id = OBJECT_ID(N'[admin].[managedpropertyboostcomponents]'))
ALTER TABLE [admin].[managedpropertyboostcomponents] DROP CONSTRAINT [FK_managedpropertyboostcomponents_managedproperties]

go
/* drop fk managedpropertyboostcomponents -> rankprofiles */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_managedpropertyboostcomponents_rankprofiles]') AND parent_object_id = OBJECT_ID(N'[admin].[managedpropertyboostcomponents]'))
ALTER TABLE [admin].[managedpropertyboostcomponents] DROP CONSTRAINT [FK_managedpropertyboostcomponents_rankprofiles]

go
/* drop fk rankprofiles -> managedproperties */
IF  EXISTS (SELECT * FROM sys.foreign_keys WHERE object_id = OBJECT_ID(N'[admin].[FK_rankprofiles_managedproperties]') AND parent_object_id = OBJECT_ID(N'[admin].[rankprofiles]'))
ALTER TABLE [admin].[rankprofiles] DROP CONSTRAINT [FK_rankprofiles_managedproperties]

go
/* drop table schemadefaults */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[schemadefaults]') AND type in (N'U'))
DROP TABLE [admin].[schemadefaults]

go
/* create table schemadefaults */
CREATE TABLE [admin].[schemadefaults](
	[table] [varchar](256) NOT NULL,
	[column] [varchar](256) NOT NULL,
	[value] [varchar](1024) NOT NULL,
	[type] [int] NOT NULL,
 CONSTRAINT [PK_schemadefaults_1] PRIMARY KEY CLUSTERED 
(
	[table] ASC,
	[column] ASC
)WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
) ON [PRIMARY]

go
/* drop table schemainternalconfigs */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[schemainternalconfigs]') AND type in (N'U'))
DROP TABLE [admin].[schemainternalconfigs]

go
/* create table schemainternalconfigs */
CREATE TABLE [admin].[schemainternalconfigs](
	[table] [varchar](256) NOT NULL,
	[id] [bigint] NOT NULL,
	[name] [varchar] (512) NOT NULL,
	[value] [varchar](1024) NOT NULL,
	[type] [int] NOT NULL,
 CONSTRAINT [PK_schemainternalconfigs_1] PRIMARY KEY CLUSTERED 
(
	[table] ASC,
	[id] ASC,
	[name] ASC
)WITH (PAD_INDEX  = OFF, STATISTICS_NORECOMPUTE  = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS  = ON, ALLOW_PAGE_LOCKS  = ON) ON [PRIMARY]
) ON [PRIMARY]

go
/* drop table managedproperties */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[managedproperties]') AND type in (N'U'))
DROP TABLE [admin].[managedproperties]

go
/* create table managedproperties */
CREATE TABLE [admin].[managedproperties](
	[id] [bigint] IDENTITY(1,1) NOT NULL,
	[name] [varchar](256) COLLATE SQL_Latin1_General_CP1_CI_AS NOT NULL,
	[type] [int] NOT NULL,
	[isdeletable] [bit] NULL,
	[ismappable] [bit] NULL,
	[description] [varchar](1024) COLLATE SQL_Latin1_General_CP1_CI_AS NULL,
	[islemmatized] [bit] NULL,
	[maxindexsize] [bigint] NULL,
	[maxresultsize] [bigint] NULL,
	[ismergedcrawledproperty] [bit] NULL,
	[isqueryable] [bit] NULL,
	[isrefiner] [bit] NULL,
	[sortabletype] [int] NULL,
	[summarytype] [int] NULL,
	[resultfallbackref] [bigint] NULL,
	[issubstring] [bit] NULL,
	[decimalplaces] [int] NULL,	
	[ismapped] [bit] NULL,
	[ishidden] [bit] NULL,
	[isinternal] [bit] NULL,
	unique (name),
 CONSTRAINT [PK_managedproperties] PRIMARY KEY CLUSTERED 
(
	[id] ASC
)WITH (PAD_INDEX  = OFF, IGNORE_DUP_KEY = OFF) ON [PRIMARY]
) ON [PRIMARY]

go
ALTER TABLE [admin].[managedproperties]  WITH CHECK ADD  CONSTRAINT [FK_managedproperties_managedproperties] FOREIGN KEY([resultfallbackref])
REFERENCES [admin].[managedproperties] ([id])
go
ALTER TABLE [admin].[managedproperties] CHECK CONSTRAINT [FK_managedproperties_managedproperties]


go
/* drop table categories */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[categories]') AND type in (N'U'))
DROP TABLE [admin].[categories]

go
/* create table categories */
go
CREATE TABLE [admin].[categories](
	[id] [bigint] IDENTITY(1,1) NOT NULL,
	[name] [varchar](256) COLLATE SQL_Latin1_General_CP1_CI_AS NOT NULL,
	[ismappedtocontents] [bit] NULL,
	[isnewpropertiesdiscoverable] [bit] NULL,
	unique (name),
 CONSTRAINT [PK_categories] PRIMARY KEY CLUSTERED 
(
	[id] ASC
)WITH (PAD_INDEX  = OFF, IGNORE_DUP_KEY = OFF) ON [PRIMARY]
) ON [PRIMARY]


go
/* drop table propsetcategorymappings */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[propsetcategorymappings]') AND type in (N'U'))
DROP TABLE [admin].[propsetcategorymappings]

go
/* create table propsetcategorymappings */
CREATE TABLE [admin].[propsetcategorymappings](
	[propset] [uniqueidentifier] PRIMARY KEY NOT NULL,
	[categoriesid] [bigint] NOT NULL,
 )

go
ALTER TABLE [admin].[propsetcategorymappings]  WITH CHECK ADD  CONSTRAINT [FK_propsetcategorymappings_categories] FOREIGN KEY([categoriesid])
REFERENCES [admin].[categories] ([id])
go
ALTER TABLE [admin].[propsetcategorymappings] CHECK CONSTRAINT [FK_propsetcategorymappings_categories]


go
/* drop table crawledproperties */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[crawledproperties]') AND type in (N'U'))
DROP TABLE [admin].[crawledproperties]

go
/* create table crawledproperties */
CREATE TABLE [admin].[crawledproperties](
	[id] [bigint] IDENTITY(1,1) NOT NULL,
	[name] [varchar](440) COLLATE SQL_Latin1_General_CP1_CI_AS NOT NULL,
	[varianttype] [int] NOT NULL,
	[isnameenum] [bit] NULL,
	[ismultivalued] [bit] NULL,
	[ismappedtocontents] [bit] NULL,
	[propset] [uniqueidentifier] NOT NULL,
	unique(name,varianttype,propset),
 CONSTRAINT [PK_crawledproperties] PRIMARY KEY CLUSTERED 
(
	[id] ASC
)WITH (PAD_INDEX  = OFF, IGNORE_DUP_KEY = OFF) ON [PRIMARY]
) ON [PRIMARY]

go
ALTER TABLE [admin].[crawledproperties]  WITH CHECK ADD  CONSTRAINT [FK_crawledproperties_propset] FOREIGN KEY([propset])
REFERENCES [admin].[propsetcategorymappings] ([propset])
go
ALTER TABLE [admin].[crawledproperties] CHECK CONSTRAINT [FK_crawledproperties_propset]

/* drop table crawledpropertiesmappings*/
go
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[crawledpropertiesmappings]') AND type in (N'U'))
DROP TABLE [admin].[crawledpropertiesmappings]

/* create table crawledpropertiesmappings */
CREATE TABLE [admin].[crawledpropertiesmappings](
	[id] [bigint] IDENTITY(1,1) NOT NULL,
	[crawledpropertiesid] [bigint] NOT NULL,
	[managedpropertiesid] [bigint] NOT NULL,
 CONSTRAINT [PK_crawledpropertiesmappings] PRIMARY KEY CLUSTERED 
(
	[id] ASC
)WITH (PAD_INDEX  = OFF, IGNORE_DUP_KEY = OFF) ON [PRIMARY]
) ON [PRIMARY]

go
ALTER TABLE [admin].[crawledpropertiesmappings]  WITH CHECK ADD  CONSTRAINT [FK_crawledpropertiesmappings_crawledproperties] FOREIGN KEY([crawledpropertiesid])
REFERENCES [admin].[crawledproperties] ([id])
go
ALTER TABLE [admin].[crawledpropertiesmappings] CHECK CONSTRAINT [FK_crawledpropertiesmappings_crawledproperties]
go
ALTER TABLE [admin].[crawledpropertiesmappings]  WITH CHECK ADD  CONSTRAINT [FK_crawledpropertiesmappings_managedproperties] FOREIGN KEY([managedpropertiesid])
REFERENCES [admin].[managedproperties] ([id])
go
ALTER TABLE [admin].[crawledpropertiesmappings] CHECK CONSTRAINT [FK_crawledpropertiesmappings_managedproperties]

go
/* drop table fulltextindexes */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[fulltextindexes]') AND type in (N'U'))
DROP TABLE [admin].[fulltextindexes]

go
/* create table fulltextindexes */
CREATE TABLE [admin].[fulltextindexes](
	[id] [bigint] IDENTITY(1,1) NOT NULL,
	[name] [varchar](256) COLLATE SQL_Latin1_General_CP1_CI_AS NOT NULL,
	[description] [varchar](1024) COLLATE SQL_Latin1_General_CP1_CI_AS NULL,
	[islemmatized] [bit] NULL,
	[isdefault] [bit] NULL,
	[isdeletable] [bit] NULL,
	unique (name),
 CONSTRAINT [PK_fulltextindexes] PRIMARY KEY CLUSTERED 
(
	[id] ASC
)WITH (PAD_INDEX  = OFF, IGNORE_DUP_KEY = OFF) ON [PRIMARY]
) ON [PRIMARY]


go
/* drop table fulltextindexmappings */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[fulltextindexmappings]') AND type in (N'U'))
DROP TABLE [admin].[fulltextindexmappings]

go
/* create table fulltextindexmappings */
CREATE TABLE [admin].[fulltextindexmappings](
	[importancelevel] [int] NOT NULL,
	[managedpropertiesid] [bigint] NOT NULL,
	[fulltextindexesid] [bigint] NOT NULL,
		constraint PK_fulltextindexmappings primary key
	(
		managedpropertiesid,
		fulltextindexesid
	)
) ON [PRIMARY]

go
ALTER TABLE [admin].[fulltextindexmappings]  WITH CHECK ADD  CONSTRAINT [FK_fulltextindexmappings_fulltextindexes] FOREIGN KEY([fulltextindexesid])
REFERENCES [admin].[fulltextindexes] ([id])
go
ALTER TABLE [admin].[fulltextindexmappings] CHECK CONSTRAINT [FK_fulltextindexmappings_fulltextindexes]
go
ALTER TABLE [admin].[fulltextindexmappings]  WITH CHECK ADD  CONSTRAINT [FK_fulltextindexmappings_managedproperties] FOREIGN KEY([managedpropertiesid])
REFERENCES [admin].[managedproperties] ([id])
go
ALTER TABLE [admin].[fulltextindexmappings] CHECK CONSTRAINT [FK_fulltextindexmappings_managedproperties]

go
/* drop table refiners */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[refiners]') AND type in (N'U'))
DROP TABLE [admin].[refiners]

go
/* create table refiners */
CREATE TABLE [admin].[refiners](
	[id] [bigint] IDENTITY(1,1) NOT NULL,
	[managedpropertiesid] [bigint] NOT NULL,
	[algorithm] [int] NULL,
	[anchoring] [int] NULL,
	[cutoffmaxbuckets] [bigint] NULL,
	[defaultvalue] [varchar](512) COLLATE SQL_Latin1_General_CP1_CI_AS NULL,
	[divisor] [float] NULL,
	[intervals] [int] NULL,
	[resolution] [int] NULL,
	[refinementtype] [int] NULL,
 CONSTRAINT [PK_refiners] PRIMARY KEY CLUSTERED 
(
	[id] ASC
)WITH (PAD_INDEX  = OFF, IGNORE_DUP_KEY = OFF) ON [PRIMARY]
) ON [PRIMARY]

go
ALTER TABLE [admin].[refiners]  WITH CHECK ADD  CONSTRAINT [FK_refiners_managedproperties] FOREIGN KEY([managedpropertiesid])
REFERENCES [admin].[managedproperties] ([id])
go
ALTER TABLE [admin].[refiners] CHECK CONSTRAINT [FK_refiners_managedproperties]



go
/* drop table rankprofiles */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[rankprofiles]') AND type in (N'U'))
DROP TABLE [admin].[rankprofiles]

go
/* drop table rankprofiles */
CREATE TABLE [admin].[rankprofiles](
	[id] [bigint] IDENTITY(1,1) NOT NULL,
	[name] [varchar](256) COLLATE SQL_Latin1_General_CP1_CI_AS NOT NULL,
	[isdefault] [bit] NOT NULL,
	[rankmodelname] [varchar](256) COLLATE SQL_Latin1_General_CP1_CI_AS NOT NULL,
	[stopwordthreshold] [bigint] NOT NULL,
	[positionstopwordthreshold] [bigint] NOT NULL,
	[qualityweight] [int] NOT NULL,
	[authorityweight] [int] NOT NULL,
	[queryauthorityweight] [int] NOT NULL,
	[freshnessweight] [int] NOT NULL,
	[freshnessresolution] [int] NOT NULL,
	[freshnessmanagedpropertyid] [bigint] NOT NULL,
	unique (name),
 CONSTRAINT [PK_rankprofiles] PRIMARY KEY CLUSTERED 
(
	[id] ASC
)WITH (PAD_INDEX  = OFF, IGNORE_DUP_KEY = OFF) ON [PRIMARY],
 CONSTRAINT [UX_rankprofiles] UNIQUE NONCLUSTERED 
(
	[name] ASC
)WITH (PAD_INDEX  = OFF, IGNORE_DUP_KEY = OFF) ON [PRIMARY]
) ON [PRIMARY]

go
ALTER TABLE [admin].[rankprofiles]  WITH CHECK ADD CONSTRAINT [FK_rankprofiles_managedproperties] FOREIGN KEY([freshnessmanagedpropertyid])
REFERENCES [admin].[managedproperties] ([id])

go
/* drop table fulltextindexrankcomponents */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[fulltextindexrankcomponents]') AND type in (N'U'))
DROP TABLE [admin].[fulltextindexrankcomponents]

go
/* create table fulltextindexrankcomponents */
CREATE TABLE [admin].[fulltextindexrankcomponents](
	[rankprofilesid] [bigint] NOT NULL,
	[fulltextindexesid] [bigint] NOT NULL,
	[level1weight] [int] NOT NULL,
	[level2weight] [int] NOT NULL,
	[level3weight] [int] NOT NULL,
	[level4weight] [int] NOT NULL,
	[level5weight] [int] NOT NULL,
	[level6weight] [int] NOT NULL,
	[level7weight] [int] NOT NULL,
	[proximityweight] [int] NOT NULL,
	[contextweight] [int] NOT NULL,
	constraint PK_fulltextindexrankcomponents primary key
	(
		rankprofilesid,
		fulltextindexesid
	)
) ON [PRIMARY]

go
ALTER TABLE [admin].[fulltextindexrankcomponents]  WITH CHECK ADD  CONSTRAINT [FK_fulltextindexrankcomponents_fulltextindexes] FOREIGN KEY([fulltextindexesid])
REFERENCES [admin].[fulltextindexes] ([id])
go
ALTER TABLE [admin].[fulltextindexrankcomponents] CHECK CONSTRAINT [FK_fulltextindexrankcomponents_fulltextindexes]
go
ALTER TABLE [admin].[fulltextindexrankcomponents]  WITH CHECK ADD  CONSTRAINT [FK_fulltextindexrankcomponents_rankprofiles] FOREIGN KEY([rankprofilesid])
REFERENCES [admin].[rankprofiles] ([id])
go
ALTER TABLE [admin].[fulltextindexrankcomponents] CHECK CONSTRAINT [FK_fulltextindexrankcomponents_rankprofiles]


go
/* drop table qualitycomponents */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[qualitycomponents]') AND type in (N'U'))
DROP TABLE [admin].[qualitycomponents]

go
/* create table qualitycomponents */
CREATE TABLE [admin].[qualitycomponents](
	[rankprofileid] [bigint] NOT NULL,
	[managedpropertiesid] [bigint] NOT NULL,
	[weight] [int] NOT NULL,
	constraint PK_qualitycomponents primary key
	(
		rankprofileid,
		managedpropertiesid
	)
) ON [PRIMARY]

go
ALTER TABLE [admin].[qualitycomponents]  WITH CHECK ADD  CONSTRAINT [FK_qualitycomponents_managedproperties] FOREIGN KEY([managedpropertiesid])
REFERENCES [admin].[managedproperties] ([id])
go
ALTER TABLE [admin].[qualitycomponents] CHECK CONSTRAINT [FK_qualitycomponents_managedproperties]
go
ALTER TABLE [admin].[qualitycomponents]  WITH CHECK ADD  CONSTRAINT [FK_qualitycomponents_rankprofiles] FOREIGN KEY([rankprofileid])
REFERENCES [admin].[rankprofiles] ([id])
go
ALTER TABLE [admin].[qualitycomponents] CHECK CONSTRAINT [FK_qualitycomponents_rankprofiles]


go
/* drop table managedpropertyboostcomponents */
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[admin].[managedpropertyboostcomponents]') AND type in (N'U'))
DROP TABLE [admin].[managedpropertyboostcomponents]

go
/* create table managedpropertyboostcomponents */
CREATE TABLE [admin].[managedpropertyboostcomponents](
	[id] [bigint] IDENTITY(1,1) NOT NULL,
	[rankprofilesid] [bigint] NOT NULL,
	[managedpropertiesid] [bigint] NOT NULL,
	[boostvalue] [varchar](2048) COLLATE SQL_Latin1_General_CP1_CI_AS NOT NULL,
	unique (rankprofilesid, managedpropertiesid, boostvalue),
	constraint PK_managedpropertyboostcomponents primary key
	(
		id
	)
) ON [PRIMARY]

go
ALTER TABLE [admin].[managedpropertyboostcomponents]  WITH CHECK ADD  CONSTRAINT [FK_managedpropertyboostcomponents_managedproperties] FOREIGN KEY([managedpropertiesid])
REFERENCES [admin].[managedproperties] ([id])
go
ALTER TABLE [admin].[managedpropertyboostcomponents] CHECK CONSTRAINT [FK_managedpropertyboostcomponents_managedproperties]
go
ALTER TABLE [admin].[managedpropertyboostcomponents]  WITH CHECK ADD  CONSTRAINT [FK_managedpropertyboostcomponents_rankprofiles] FOREIGN KEY([rankprofilesid])
REFERENCES [admin].[rankprofiles] ([id])
go
ALTER TABLE [admin].[managedpropertyboostcomponents] CHECK CONSTRAINT [FK_managedpropertyboostcomponents_rankprofiles]


/*****************************
 Insert default schema values
******************************/

/** Category : SharePoint */
SET IDENTITY_INSERT [admin].categories ON
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (1, 'SharePoint', 1, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (2, 'Mail', 1, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (3, 'Office', 1, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (4, 'Basic', 1, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (5, 'Web', 1, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (6, 'OutsideIn', 1, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (7, 'MESG Linguistics', 0, 0)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (8, 'Enterprise Crawler', 0, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (9, 'Format Information', 0, 0)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (10, 'Managed Metadata', 0, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (11, 'JDBC', 1, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (12, 'Lotus Notes', 1, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (13, 'People', 0, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (14, 'Notes', 0, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (15, 'Business Data', 1, 1)
INSERT [admin].categories (id, name, ismappedtocontents, isnewpropertiesdiscoverable) VALUES (16, 'FAST Search Connector', 0, 0)
SET IDENTITY_INSERT [admin].categories OFF
go

INSERT [admin].propsetcategorymappings VALUES ('00020329-0000-0000-c000-000000000046', 1)
INSERT [admin].propsetcategorymappings VALUES ('00130329-0000-0130-c000-000000131346', 1)
INSERT [admin].propsetcategorymappings VALUES ('00140329-0000-0140-c000-000000141446', 1)
INSERT [admin].propsetcategorymappings VALUES ('00020386-0000-0000-c000-000000000046', 2)
INSERT [admin].propsetcategorymappings VALUES ('aa568eec-e0e5-11cf-8fda-00aa00a14f93', 2)
INSERT [admin].propsetcategorymappings VALUES ('f29f85e0-4ff9-1068-ab91-08002b27b3d9', 3)
INSERT [admin].propsetcategorymappings VALUES ('d5cdd502-2e9c-101b-9397-08002b2cf9ae', 3)
INSERT [admin].propsetcategorymappings VALUES ('560c36c0-503a-11cf-baa1-00004c752a9a', 4)
INSERT [admin].propsetcategorymappings VALUES ('0b63e343-9ccc-11d0-bcdb-00805fccce04', 4)
INSERT [admin].propsetcategorymappings VALUES ('0b63e350-9ccc-11d0-bcdb-00805fccce04', 4)
INSERT [admin].propsetcategorymappings VALUES ('b725f130-47ef-101a-a5f1-02608c9eebac', 4)
INSERT [admin].propsetcategorymappings VALUES ('49691c90-7e17-101a-a91c-08002b2ecda9', 4)
INSERT [admin].propsetcategorymappings VALUES ('d1b5d3f0-c0b3-11cf-9a92-00a0c908dbf1', 5)
INSERT [admin].propsetcategorymappings VALUES ('70eb7a10-55d9-11cf-b75b-00aa0051fe20', 5)
INSERT [admin].propsetcategorymappings VALUES ('c82bf596-b831-11d0-b733-00aa00a1ebd2', 5)
INSERT [admin].propsetcategorymappings VALUES ('c82bf597-b831-11d0-b733-00aa00a1ebd2', 5)
INSERT [admin].propsetcategorymappings VALUES ('0f451d82-37a2-4831-a5d7-e5d57c3ad793', 6)
INSERT [admin].propsetcategorymappings VALUES ('48385c54-cdfc-4e84-8117-c95b3cf8911c', 7)
INSERT [admin].propsetcategorymappings VALUES ('63e90878-0292-490d-8b7c-f3905a8b65fd', 8)
INSERT [admin].propsetcategorymappings VALUES ('7262a2f9-30d0-488f-a34a-126584180f74', 9)
INSERT [admin].propsetcategorymappings VALUES ('158d7563-aeff-4dbf-bf16-4a1445f0366c', 10)
INSERT [admin].propsetcategorymappings VALUES ('4cc9f20a-c782-4c48-8961-c5356f8dff89', 11)
INSERT [admin].propsetcategorymappings VALUES ('274716fd-5f36-42e2-a168-c2ef6faa3044', 12)
INSERT [admin].propsetcategorymappings VALUES ('00110329-0000-0110-c000-000000111146', 13)
INSERT [admin].propsetcategorymappings VALUES ('a373e438-7a87-11d3-b1c1-00c04f68155c', 14)
INSERT [admin].propsetcategorymappings VALUES ('2edeba9a-0fa8-4020-8a8b-30c3cdf34ccd', 15)
INSERT [admin].propsetcategorymappings VALUES ('012357BD-1113-171D-1F25-292BB0B0B0B0', 16)
go

-- `[admin].fulltextindexes`
SET IDENTITY_INSERT [admin].fulltextindexes ON
INSERT [admin].fulltextindexes (id, name, description, islemmatized, isdefault, isdeletable) VALUES (1, 'content', 'Default FullText Index', 1, 1, 1)
go

SET IDENTITY_INSERT [admin].fulltextindexes OFF


-- `[admin].managedproperties`
SET IDENTITY_INSERT [admin].managedproperties ON
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (1, 'Title', 1, 0, 1, 'The title of the document', 1, 1024, 64, 0, 1, 0, 0, 2, 1, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (2, 'teaser', 1, 1, 1, 'The summary of the document', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (3, 'body', 1, 0, 1, 'The contents of a document', 1, 16384, 512, 0, 0, 0, 0, 2, 2, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (4, 'description', 1, 1, 1, 'Description of a doument', 1, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (5, 'anchortext', 1, 0, 0, 'Anchor text pointing to a document', 0, 1024, 64, 0, 1, 0, 0, 0, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (6, 'assocqueries', 1, 0, 0, 'Queries that are typically associated with this document', 0, 1024, 64, 0, 1, 0, 0, 0, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (7, 'Keywords', 1, 1, 1, 'Keywords for this document', 1, 1024, 64, 0, 1, 0, 0, 0, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (8, 'ContentType', 1, 1, 1, 'Content type for this document', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (9, 'format', 1, 1, 1, '', 0, 1024, 64, 0, 1, 1, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (10, 'language', 1, 1, 1, 'The language of the document', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (11, 'languages', 1, 1, 1, '', 0, 1024, 64, 0, 1, 1, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (12, 'charset', 1, 1, 1, 'The character set used in the document', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (13, 'urls', 1, 0, 0, 'The set of urls pointing to this document', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (14, 'url', 1, 0, 0, 'The URL of the document', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 1, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (15, 'domain', 1, 0, 0, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (16, 'tld', 1, 0, 0, 'Top level domain', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (17, 'Path', 1, 0, 1, 'URI path', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 1, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (18, 'urlkeywords', 1, 0, 0, 'Keywords extracted from the URL', 0, 1024, 64, 0, 1, 0, 0, 0, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (20, 'processingtime', 6, 1, 1, 'The time this document was processed by the document processing pipeline', 0, 1024, 64, 0, 1, 0, 1, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (21, 'docdatetime', 6, 1, 1, 'The time this document was created', 0, 1024, 64, 0, 1, 1, 1, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (22, 'Size', 2, 1, 1, 'The size of the document', 0, 1024, 64, 0, 1, 1, 1, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (23, 'docvector', 1, 0, 1, 'The docvector', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (24, 'hwboost', 2, 1, 1, 'The static rank of the document', 0, 1024, 64, 0, 1, 0, 1, 0, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (25, 'docrank', 2, 0, 1, 'The docrank of the document', 0, 1024, 64, 0, 1, 0, 1, 0, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (26, 'siterank', 2, 0, 1, 'The site rank of the document', 0, 1024, 64, 0, 1, 0, 1, 0, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (27, 'urldepthrank', 2, 0, 1, 'The urldepth rank of the document', 0, 1024, 64, 0, 1, 0, 1, 0, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (28, 'docacl', 1, 0, 1, 'The ACL (security) attributes for this document', 0, 1024, 64, 0, 1, 0, 0, 0, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (29, 'docaclsystemid', 1, 0, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (30, 'Author', 1, 1, 1, 'Author of a document', 0, 1024, 64, 1, 1, 1, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (31, 'CreatedBy', 1, 1, 1, 'Creator of a document', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (32, 'fileextension', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (33, 'IsDocument', 3, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (34, 'ModifiedBy', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (35, 'Account', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (36, 'AssignedTo', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (37, 'DocComments', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 0, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (38, 'DocKeywords', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 0, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (39, 'spdocid', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (40, 'DocSubject', 1, 1, 1, '', 1, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (41, 'Created', 6, 1, 1, '', 0, 1024, 64, 0, 1, 0, 1, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (42, 'Write', 6, 1, 1, '', 0, 1024, 64, 0, 1, 1, 1, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (43, 'notes', 1, 1, 1, '', 0, 1024, 512, 0, 1, 0, 0, 2, 43, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (44, 'SiteId', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (45, 'SiteName', 1, 1, 1, '', 0, 1024, 64, 0, 1, 1, 0, 1, NULL, 0, 3, 1, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (46, 'SiteTitle', 1, 1, 1, '', 1, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (47, 'spsiteurl', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (48, 'status', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (49, 'crawledpropertiescontent', 1, 0, 0, '', 0, 1024, 64, 0, 0, 0, 0, 2, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (50, 'crawledpropertynames', 1, 1, 0, '', 0, 1024, 64, 0, 1, 0, 0, 0, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (51, 'Companies', 1, 0, 0, '', 0, 1024, 64, 1, 1, 1, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (52, 'locations', 1, 0, 0, '', 0, 1024, 64, 1, 1, 1, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (53, 'personnames', 1, 0, 0, '', 0, 1024, 64, 1, 1, 1, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (61, 'companyteaser', 1, 0, 0, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (62, 'locationteaser', 1, 0, 0, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (63, 'personnameteaser', 1, 0, 0, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (64, 'Company', 1, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (65, 'documentsignature', 2, 0, 1, 'ID used for duplicate collapsing', 0, 1024, 64, 0, 1, 0, 1, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (66, 'Site', 1, 0, 1, '', 0, 1024, 64, 0, 1, 0, 0, 0, NULL, 0, 3, 1, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (67, 'DetectedLanguage', 1, 0, 0, 'The primary detected language of the document', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (68, 'owsmetadatafacetinfo', 1, 0, 0, 'ECM Taxonomy field', 0, 1024, 64, 0, 1, 1, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (69, 'owstaxid', 1, 0, 0, 'ECM Taxonomy field', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (70, 'owstaxidmetadataalltagsinfo', 1, 0, 0, 'ECM Taxonomy field', 0, 1024, 64, 1, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (71, 'contentclass', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (72, 'PictureThumbnailURL', 1, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (73, 'EndDate', 6, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (74, 'ImageDateCreated', 6, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (75, 'DisplayDate', 6, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (76, 'PictureHeight', 2, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (77, 'PictureWidth', 2, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (78, 'IsEmptyList', 3, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (79, 'IsListItem', 3, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (80, 'Location', 1, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (81, 'Priority', 1, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (82, 'Purpose', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 0, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (83, 'ServerRedirectedURL', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 1, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (84, 'StartDate', 6, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 0, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (85, 'OWSURL', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (86, 'MetadataAuthor', 1, 1, 1, '', 0, 1024, 64, 1, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (87, 'Filename', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (88, 'Contents', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 2, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (89, 'owsSPLocationInfo', 1, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (90, 'owstaxIdSPLocationInfo', 1, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (91, 'owstaxIdSPLocationList', 1, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (92, 'owstaxIdSPLocationSite', 1, 1, 1, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (93, 'sizelabel', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (94, 'CollapsingStatus', 2, 0, 0, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (97, 'WorkEmail', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (98, 'FilterMetaData', 2, 0, 0, '', 0, 1024, 64, 0, 0, 0, 0, 0, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (99, 'HitHighlightedProperties', 1, 0, 0, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (100, 'HitHighlightedSummary', 1, 0, 0, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (101, 'OWSItemURL', 1, 0, 0, '', 0, 1024, 64, 0, 0, 0, 0, 0, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (103, 'SchemaSignature', 2, 0, 0, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (104, 'WorkId', 2, 0, 0, '', 0, 1024, 64, 0, 0, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (105, 'eetitle', 1, 0, 0, 'internal title property used by extractors and vectorizer', 0, 1024, 64, 0, 0, 0, 0, 0, NULL, 0, 3, 0, 1, 1)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (106, 'UserName', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (107, 'JobTitle', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (108, 'OrgNames', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (109, 'MobilePhone', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (110, 'WorkPhone', 1, 1, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (111, 'ContentSource', 1, 0, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (112, 'WebId', 1, 0, 1, '', 0, 1024, 64, 0, 1, 0, 0, 1, NULL, 0, 3, 0, 0, 0)
INSERT [admin].managedproperties (id, name, type, isdeletable, ismappable, description, islemmatized, maxindexsize, maxresultsize, ismergedcrawledproperty, isqueryable, isrefiner, sortabletype, summarytype, resultfallbackref, issubstring, decimalplaces, ismapped, ishidden, isinternal) VALUES (113, 'WikiCategory', 1, 0, 1, '', 0, 1024, 64, 1, 1, 1, 0, 1, NULL, 0, 3, 0, 0, 1)
/** NB: When adding a new managed property, remember to also add a refiner configuration (independant of its value of isrefiner) */
go
SET IDENTITY_INSERT [admin].managedproperties OFF

/** Crawled Properties */
SET IDENTITY_INSERT [admin].crawledproperties ON
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (1, 'ows_Name', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (2, 'ows_AssignedTo', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (3, 'ows_Assigned_x0020_To', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (4, '6', 31, 1, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (5, '4', 31, 1, 0, 0, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (6, '4', 30, 1, 0, 0, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (7, 'primary_author', 31, 0, 0, 0, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (8, 'ows_Company', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (9, 'format', 31, 0, 0, 0, '7262a2f9-30d0-488f-a34a-126584180f74')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (10, 'mime', 31, 0, 0, 0, '7262a2f9-30d0-488f-a34a-126584180f74')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (11, '5', 31, 1, 0, 1, '0b63e350-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (12, 'ows_ContentType', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (13, '12', 64, 1, 0, 1, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (14, '15', 64, 1, 0, 1, 'b725f130-47ef-101a-a5f1-02608c9eebac')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (15, 'creation_date', 64, 0, 0, 1, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (16, 'ows_Created_x0020_By', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (17, '2', 31, 1, 0, 1, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (18, '2', 30, 1, 0, 1, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (19, 'title', 31, 0, 0, 1, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (20, 'urn:schemas.microsoft.com:fulltextqueryinfo:displaytitle', 31, 0, 0, 1, '0b63e350-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (21, 'fallbacktitle', 31, 0, 0, 1, '48385c54-cdfc-4e84-8117-c95b3cf8911c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (22, '6', 30, 1, 0, 1, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (23, 'comment', 31, 0, 0, 1, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (24, '6', 31, 1, 0, 1, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (25, 'DESCRIPTION', 31, 0, 0, 1, 'd1b5d3f0-c0b3-11cf-9a92-00a0c908dbf1')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (26, '3', 31, 1, 0, 0, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (27, 'ows_EMail', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (28, 'ows_EMail_x0020_', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (29, 'urn:schemas.microsoft.com:sharepoint:portal:isdocument', 20, 0, 0, 1, '00140329-0000-0140-c000-000000141446')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (30, 'urn:schemas.microsoft.com:sharepoint:portal:isdocument', 20, 0, 0, 0, '00020329-0000-0000-c000-000000000046')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (31, '22', 20, 1, 0, 1, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (32, '5', 31, 1, 0, 0, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (33, '5', 30, 1, 0, 0, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (34, 'keywords', 31, 0, 0, 1, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (35, 'ows_Keywords', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (36, '13', 64, 1, 0, 1, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (37, '14', 64, 1, 0, 1, 'b725f130-47ef-101a-a5f1-02608c9eebac')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (38, '16', 64, 1, 0, 1, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (39, 'ows_Modified', 64, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (40, 'last_save_date', 64, 0, 0, 1, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (41, 'revision_date', 64, 0, 0, 1, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (42, 'ows_ModifiedBy', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (43, 'ows_Modified_x0020_By', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (44, '8', 31, 1, 0, 0, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (45, '11', 31, 1, 0, 1, 'b725f130-47ef-101a-a5f1-02608c9eebac')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (46, '9', 31, 1, 0, 1, '49691c90-7e17-101a-a91c-08002b2ecda9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (47, '2', 31, 1, 0, 1, '70eb7a10-55d9-11cf-b75b-00aa0051fe20')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (48, 'ows_SiteID', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (49, '4', 31, 1, 0, 1, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (50, 'ows_SiteName', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (51, '12', 19, 1, 0, 1, 'b725f130-47ef-101a-a5f1-02608c9eebac')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (52, 'ows_ImageSize', 20, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (53, 'companies', 31, 0, 0, 0, '48385c54-cdfc-4e84-8117-c95b3cf8911c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (54, 'locations', 31, 0, 0, 0, '48385c54-cdfc-4e84-8117-c95b3cf8911c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (55, 'personnames', 31, 0, 0, 0, '48385c54-cdfc-4e84-8117-c95b3cf8911c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (56, 'Artist', 31, 0, 0, 0, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (57, 'UserComment', 31, 0, 0, 0, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (58, 'DateTime', 64, 0, 0, 0, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (59, 'ows_MetadataFacetInfo', 31, 0, 0, 0, '158d7563-aeff-4dbf-bf16-4a1445f0366c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (60, 'ows_taxId_MetadataAllTagsInfo', 31, 0, 0, 0, '158d7563-aeff-4dbf-bf16-4a1445f0366c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (61, 'allTags', 31, 0, 0, 0, '158d7563-aeff-4dbf-bf16-4a1445f0366c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (62, 'wholewords1', 31, 0, 0, 0, '48385c54-cdfc-4e84-8117-c95b3cf8911c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (63, 'wholewords2', 31, 0, 0, 0, '48385c54-cdfc-4e84-8117-c95b3cf8911c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (64, 'wholewords3', 31, 0, 0, 0, '48385c54-cdfc-4e84-8117-c95b3cf8911c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (65, 'wordparts1', 31, 0, 0, 0, '48385c54-cdfc-4e84-8117-c95b3cf8911c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (66, 'wordparts2', 31, 0, 0, 0, '48385c54-cdfc-4e84-8117-c95b3cf8911c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (67, 'mime', 31, 0, 0, 0, '63e90878-0292-490d-8b7c-f3905a8b65fd')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (68, 'size', 20, 0, 0, 0, '63e90878-0292-490d-8b7c-f3905a8b65fd')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (71, 'rss.title', 31, 0, 0, 0, '63e90878-0292-490d-8b7c-f3905a8b65fd')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (72, 'rss.description', 31, 0, 0, 0, '63e90878-0292-490d-8b7c-f3905a8b65fd')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (73, 'rss.pubdate', 64, 0, 0, 0, '63e90878-0292-490d-8b7c-f3905a8b65fd')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (74, 'sitemap.title', 31, 0, 0, 0, '63e90878-0292-490d-8b7c-f3905a8b65fd')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (75, 'sitemap.description', 31, 0, 0, 0, '63e90878-0292-490d-8b7c-f3905a8b65fd')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (77, 'crawltime', 64, 0, 0, 0, '63e90878-0292-490d-8b7c-f3905a8b65fd')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (78, 'http_lastmodified', 64, 0, 0, 0, '63e90878-0292-490d-8b7c-f3905a8b65fd')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (79, 'url', 31, 0, 0, 0, '63e90878-0292-490d-8b7c-f3905a8b65fd')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (80, 'detectedlanguage', 31, 0, 0, 0, '48385c54-cdfc-4e84-8117-c95b3cf8911c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (81, 'size', 3, 0, 0, 0, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (82, 'created', 64, 0, 0, 0, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (83, 'subject', 31, 0, 0, 0, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (84, 'lastmodified', 64, 0, 0, 0, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (85, 'FileExtension', 31, 0, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (86, 'ows_File_x0020_Type', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (87, 'ows_FileType', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (88, 'ext', 31, 0, 0, 0, '7262a2f9-30d0-488f-a34a-126584180f74')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (89, '8', 31, 1, 0, 0, '49691c90-7e17-101a-a91c-08002b2ecda9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (90, 'CONTENT-TYPE', 31, 0, 0, 0, 'd1b5d3f0-c0b3-11cf-9a92-00a0c908dbf1')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (91, 'lastaccessed', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (92, 'dbtitle', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (93, 'dbtemplate', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (94, 'dbpath', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (95, 'dbcategories', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (96, 'docpath', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (97, 'uid', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (98, 'notesurl', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (99, 'form', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (100, 'database', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (101, 'docacl', 31, 0, 0, 0, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (102, 'dbserver', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (103, 'nestinglevel', 3, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (104, 'url', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (105, 'viewurl', 31, 0, 0, 1, '274716fd-5f36-42e2-a168-c2ef6faa3044')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (106, 'DAV:contentclass', 31, 0, 0, 0, '00020329-0000-0000-c000-000000000046')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (107, 'ows__dlc_DocId', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (108, 'ows_Description', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (109, 'ows_EncodedAbsThumbnailUrl', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (110, 'ows_End_x0020_Date', 64, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (111, 'ows_Image_x0020_CreateDate', 64, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (112, 'ows_ImageHeight', 20, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (113, 'ows_ImageWidth', 20, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (114, 'ows_IsEmptyList', 11, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (115, 'ows_isItem', 11, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (116, 'ows_Issue_x0020_Status', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (117, 'ows_Location', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (118, 'ows_Note', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (119, 'ows_Notes', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (120, 'ows_Priority', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (121, 'ows_Purpose', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (122, 'ows_ServerRedirectedUrl', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (123, 'ows_SiteDescription', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (124, 'ows_SPSDescription', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (125, 'ows_SPSiteURL', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (126, 'ows_Start_x0020_Date', 64, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (127, 'ows_Task_x0020_Status', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (128, 'ows_Title', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (129, 'ows_URL', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (135, '5', 31, 1, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (136, 'Author', 31, 0, 0, 0, 'a373e438-7a87-11d3-b1c1-00c04f68155c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (137, 'lastaccessed', 64, 0, 0, 0, 'a373e438-7a87-11d3-b1c1-00c04f68155c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (138, '10', 31, 1, 0, 0, 'b725f130-47ef-101a-a5f1-02608c9eebac')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (142, '19', 31, 1, 0, 0, 'b725f130-47ef-101a-a5f1-02608c9eebac')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (149, 'ows_SPLocationInfo', 31, 0, 0, 0, '158d7563-aeff-4dbf-bf16-4a1445f0366c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (150, 'ows_taxId_SPLocationInfo', 31, 0, 0, 0, '158d7563-aeff-4dbf-bf16-4a1445f0366c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (151, 'ows_taxId_SPLocationList', 31, 0, 0, 0, '158d7563-aeff-4dbf-bf16-4a1445f0366c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (152, 'ows_taxId_SPLocationSite', 31, 0, 0, 0, '158d7563-aeff-4dbf-bf16-4a1445f0366c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (153, 'DAV:iscollection', 11, 0, 0, 0, '00020329-0000-0000-c000-000000000046')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (154, 'urn:schemas.microsoft.com:fulltextqueryinfo:xmlfilter:Doc/http://www.w3.org/XML/1998/namespace:lang', 11, 0, 0, 0, '00020329-0000-0000-c000-000000000046')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (155, 'urn:schemas.microsoft.com:fulltextqueryinfo:xmlfilter:Doc/SPS_ContentId', 11, 0, 0, 0, '00020329-0000-0000-c000-000000000046')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (156, 'urn:schemas.microsoft.com:fulltextqueryinfo:xmlfilter:Doc/SPS_ContentType', 11, 0, 0, 0, '00020329-0000-0000-c000-000000000046')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (157, 'urn:schemas.microsoft.com:fulltextqueryinfo:xmlfilter:Doc/SPS_LanguageLocale', 11, 0, 0, 0, '00020329-0000-0000-c000-000000000046')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (158, 'urn:schemas-microsoft-com:publishing:PluggableSecurityTrimmerId', 3, 0, 0, 0, '00020329-0000-0000-c000-000000000046')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (159, 'Content-Class', 31, 0, 0, 0, '00020386-0000-0000-c000-000000000046')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (160, 'ChangeID', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (161, 'ChangeIDEnd', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (162, 'CrawlLogLevel', 20, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (163, 'CRC', 20, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (164, 'ObjectID', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (165, 'ows__UIVersionString', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (166, 'ows_AuthorUserId', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (167, 'ows_BaseName', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (168, 'ows_Category', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (169, 'ows_Cell_x0020_Phone', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (170, 'ows_CellPhone', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (171, 'ows_ConnectionType', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (172, 'ows_Created', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (173, 'ows_Created_x0020_Date', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (174, 'ows_Department', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (175, 'ows_End_Anchor', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (176, 'ows_End_x0020_Date', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (177, 'ows_EndDate', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (178, 'ows_FileDirRef', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (179, 'ows_FileLeafRef', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (180, 'ows_FileRef', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (181, 'ows_First_x0020_Name', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (182, 'ows_FirstName', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (183, 'ows_Full_x0020_Name', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (184, 'ows_FullName', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (185, 'ows_Home_x0020_Phone', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (186, 'ows_HomePhone', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (187, 'ows_Image_x0020_CreateDate', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (188, 'ows_ImageCreateDate', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (189, 'ows_ImageSize', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (190, 'ows_ItemURL', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (191, 'ows_Job_x0020_Title', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (192, 'ows_JobTitle', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (193, 'ows_Last_x0020_Modified', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (194, 'ows_Last_x0020_Name', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (195, 'ows_LastName', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (196, 'ows_ListID', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (197, 'ows_Manager', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (198, 'ows_Modified', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (199, 'ows_Percent_x0020_Complete', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (200, 'ows_Percent_x0020_Completed', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (201, 'ows_PercentComplete', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (202, 'ows_Picture', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (203, 'ows_PictureURL', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (204, 'ows_Priority', 5, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (205, 'ows_Start_x0020_date', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (206, 'ows_StartDate', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (207, 'ows_URL_Anchor', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (208, 'ows_WebId', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (209, 'ows_Work_x0020_Fax', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (210, 'ows_Work_x0020_Phone', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (211, 'ows_WorkAddress', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (212, 'ows_WorkCity', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (213, 'ows_WorkCountry', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (214, 'ows_WorkFax', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (215, 'ows_WorkPhone', 31, 0, 0, 1, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (216, 'ows_WorkState', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (217, 'ows_WorkZip', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (218, 'PHFlags', 20, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (219, 'SecurityId', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (220, '0', 31, 0, 0, 0, '00140329-0000-0140-c000-000000141446')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (221, '0', 11, 0, 0, 0, '00140329-0000-0140-c000-000000141446')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (222, '0', 20, 0, 0, 0, '00140329-0000-0140-c000-000000141446')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (223, '2', 31, 1, 0, 0, '560c36c0-503a-11cf-baa1-00004c752a9a')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (224, '10', 3, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (225, '11', 8, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (226, '12', 12, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (227, '13', 11, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (228, '14', 11, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (229, '15', 65, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (230, '17', 31, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (231, '18', 31, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (232, '19', 11, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (233, '2', 31, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (234, '20', 11, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (235, '21', 11, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (236, '23', 12, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (237, '24', 31, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (238, '25', 31, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (239, '26', 31, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (240, '27', 31, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (241, '28', 31, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (242, '29', 12, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (243, '3', 31, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (244, '30', 65, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (245, '31', 31, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (246, '5', 31, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (247, '6', 65, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (248, '7', 65, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (249, '8', 72, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (250, '9', 11, 1, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (251, 'DAV:contentclass', 31, 0, 0, 0, '0b63e343-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (252, '2', 65, 1, 0, 0, '0b63e350-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (253, '4', 64, 1, 0, 0, '0b63e350-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (254, '6', 31, 1, 0, 0, '0b63e350-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (255, '7', 31, 1, 0, 0, '0b63e350-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (256, 'urn:schemas-microsoft-com:sharepoint:portal:area:CategoryUrlNavigation', 31, 0, 0, 0, '0b63e350-9ccc-11d0-bcdb-00805fccce04')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (257, 'HELPAWSKEYWORD', 31, 0, 0, 0, 'd1b5d3f0-c0b3-11cf-9a92-00a0c908dbf1')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (258, 'ROBOTS', 31, 0, 0, 0, 'd1b5d3f0-c0b3-11cf-9a92-00a0c908dbf1')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (259, 'TOPIC', 31, 0, 0, 0, 'd1b5d3f0-c0b3-11cf-9a92-00a0c908dbf1')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (260, '3', 31, 1, 0, 0, '70eb7a10-55d9-11cf-b75b-00aa0051fe20')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (261, '4', 31, 1, 0, 0, '70eb7a10-55d9-11cf-b75b-00aa0051fe20')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (262, '5', 31, 1, 0, 0, '70eb7a10-55d9-11cf-b75b-00aa0051fe20')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (263, '6', 31, 1, 0, 0, '70eb7a10-55d9-11cf-b75b-00aa0051fe20')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (264, '7', 31, 1, 0, 0, '70eb7a10-55d9-11cf-b75b-00aa0051fe20')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (265, '8', 31, 1, 0, 0, '70eb7a10-55d9-11cf-b75b-00aa0051fe20')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (266, 'IMG.ALT', 31, 0, 0, 0, '70eb7a10-55d9-11cf-b75b-00aa0051fe20')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (267, 'INPUT.ALT', 31, 0, 0, 0, '70eb7a10-55d9-11cf-b75b-00aa0051fe20')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (268, '7', 31, 0, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (269, 'att:pri-content-type', 31, 0, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (270, 'att:sub-content-type', 31, 0, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (271, 'Content-class', 31, 0, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (272, 'par:content-type:charset', 31, 0, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (273, 'Thread-Index', 31, 0, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (274, 'Thread-Topic', 31, 0, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (275, 'To', 31, 0, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (276, 'X-MimeOLE', 31, 0, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (277, 'X-MS-Has-Attach', 31, 0, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (278, 'X-MS-TNEF-Correlator', 31, 0, 0, 0, 'aa568eec-e0e5-11cf-8fda-00aa00a14f93')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (279, '2', 19, 1, 0, 0, 'c82bf596-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (280, '3', 31, 1, 0, 0, 'c82bf596-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (281, '4', 19, 1, 0, 0, 'c82bf596-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (282, 'A.ENDANCHOR', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (283, 'A.HREF', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (284, 'APPLET.CODE', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (285, 'APPLET.CODEBASE', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (286, 'AREA.HREF', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (287, 'BASE.HREF', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (288, 'BGSOUND.SRC', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (289, 'BODY.BACKGROUND', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (290, 'EMBED.SRC', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (291, 'FRAME.SRC', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (292, 'GENERATOR', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (293, 'IFRAME.SRC', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (294, 'IMG.DYNSRC', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (295, 'IMG.SRC', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (296, 'INPUT.SRC', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (297, 'LINK.HREF', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (298, 'LINK.OFFICECHILD', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (299, 'LINK.OFFICECHILDLIST', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (300, 'LINK.STYLESHEET', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (301, 'META.URL', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (302, 'OBJECT.CODE', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (303, 'OBJECT.CODEBASE', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (304, 'SCRIPT', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (305, 'STYLE', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (306, 'TABLE.BACKGROUND', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (307, 'TD.BACKGROUND', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (308, 'TH.BACKGROUND', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (309, 'TR.BACKGROUND', 31, 0, 0, 0, 'c82bf597-b831-11d0-b733-00aa00a1ebd2')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (310, 'creationdate', 64, 0, 0, 0, 'a373e438-7a87-11d3-b1c1-00c04f68155c')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (312, '16', 64, 1, 0, 0, 'b725f130-47ef-101a-a5f1-02608c9eebac')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (313, '2', 31, 1, 0, 0, 'b725f130-47ef-101a-a5f1-02608c9eebac')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (314, '-2147483646', 19, 1, 0, 0, 'b725f130-47ef-101a-a5f1-02608c9eebac')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (317, '18', 31, 1, 0, 0, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (319, '7', 31, 1, 0, 0, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (320, '9', 31, 1, 0, 0, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (321, '13', 31, 1, 0, 0, 'd5cdd502-2e9c-101b-9397-08002b2cf9ae')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (322, '14', 31, 1, 0, 0, 'd5cdd502-2e9c-101b-9397-08002b2cf9ae')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (323, '15', 31, 1, 0, 0, 'd5cdd502-2e9c-101b-9397-08002b2cf9ae')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (324, '2', 31, 1, 0, 0, 'd5cdd502-2e9c-101b-9397-08002b2cf9ae')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (325, '8', 31, 1, 0, 0, 'd5cdd502-2e9c-101b-9397-08002b2cf9ae')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (326, '4', 64, 1, 0, 0, '49691c90-7e17-101a-a91c-08002b2ecda9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (328, 'DCSEXT.EDITIONS', 31, 0, 0, 0, 'd1b5d3f0-c0b3-11cf-9a92-00a0c908dbf1') 
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (329, 'FASTSearch:HWBoost:default', 3, 0, 0, 0, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9') 
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (330, 'ows_Body', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (331, 'ows_BodyAndMore', 31, 0, 0, 0, '00130329-0000-0130-c000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (332, 'DAV:contentclass', 31, 0, 0, 0, '00140329-0000-0140-c000-000000141446')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (333, 'IMG.TITLE', 31, 0, 0, 0, '70eb7a10-55d9-11cf-b75b-00aa0051fe20')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (334, '8', 30, 1, 0, 0, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (335, '3', 30, 1, 0, 1, 'f29f85e0-4ff9-1068-ab91-08002b27b3d9')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (336, '27', 31, 1, 0, 0, 'd5cdd502-2e9c-101b-9397-08002b2cf9ae')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (337, '27', 30, 1, 0, 0, 'd5cdd502-2e9c-101b-9397-08002b2cf9ae')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (338, 'ows_Status', 31, 0, 0, 0, '00130329-0000-0130-C000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (339, 'last_saved_by', 31, 0, 0, 0, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (340, 'Item.Sender', 31, 0, 0, 0, '00020386-0000-0000-c000-000000000046')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (341, 'urn:schemas:httpmail:fromname', 31, 0, 0, 0, '00020329-0000-0000-c000-000000000046')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (342, 'Author', 31, 0, 0, 0, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (343, 'Subject', 31, 0, 0, 0, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (345, 'PixelXDimension', 31, 0, 0, 0, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (346, 'PixelYDimension', 31, 0, 0, 0, '0f451d82-37a2-4831-a5d7-e5d57c3ad793')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (347, '315', 31, 1, 0, 0, '012357BD-1113-171D-1F25-292BB0B0B0B0')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (348, 'ows_Wiki_x0020_Page_x0020_Categories', 31, 0, 0, 1, '00130329-0000-0130-C000-000000131346')
INSERT [admin].crawledproperties (id, name, varianttype, isnameenum, ismultivalued, ismappedtocontents, propset) VALUES (349, 'ows_Wiki_x0020_Page_x0020_Categories', 4127, 0, 0, 1, '00130329-0000-0130-C000-000000131346')


SET IDENTITY_INSERT [admin].crawledproperties OFF
go

-- `[admin].crawledpropertiesmappings`
SET IDENTITY_INSERT [admin].crawledpropertiesmappings ON
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (1, 1, 35)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (2, 2, 36)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (3, 3, 36)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (8, 8, 64)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (9, 9, 9)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (13, 13, 41)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (14, 14, 41)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (15, 15, 41)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (16, 82, 41)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (18, 16, 31)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (33, 32, 7)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (34, 34, 38)		/* new mapping CP keywords to MP dockeywords mapping */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (36, 33, 7)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (37, 35, 7)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (50, 48, 44)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (52, 50, 46)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (55, 53, 51)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (56, 54, 52)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (57, 55, 53)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (60, 58, 21)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (61, 59, 68)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (62, 60, 70)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (63, 61, 70)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (74, 77, 21)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (77, 80, 67)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (82, 85, 32)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (83, 86, 32)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (84, 87, 32)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (85, 88, 32)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (87, 107, 39)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (95, 109, 72)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (96, 110, 73)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (97, 111, 74)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (98, 111, 75)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (99, 112, 76)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (100, 345, 76)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (101, 113, 77)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (102, 346, 77)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (103, 114, 78)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (104, 115, 79)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (105, 117, 80)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (110, 118, 43)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (111, 119, 43)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (112, 120, 81)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (113, 121, 82)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (114, 122, 83)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (132, 125, 47)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (133, 126, 84)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (134, 116, 48)	/* CP ows_Issue_x0020_Status to MP Status */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (135, 127, 48)	/* CP ows_Issue_x0020_Task to MP Status */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (136, 336, 48)	/* CP #3:31 to MP Status */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (137, 337, 48)	/* CP #3:30 to MP Status */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (138, 338, 48)	/* CP ows_Status to MP Status */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (145, 129, 85)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (156, 29, 33)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (157, 30, 33)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (159, 31, 33)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (160, 49, 45)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (162, 10, 8)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (163, 11, 8)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (164, 12, 8)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (165, 67, 8)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (171, 135, 1)	/* CP 5 (mail) to MP Title */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (172, 17, 1)		/* CP #2:31 to MP Title */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (173, 18, 1)		/* CP #2:30 to MP Title */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (174, 19, 1)		/* CP title (outsidein) to MP Title */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (175, 71, 1)		/* CP rss.title to MP Title */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (176, 74, 1)		/* CP sitemap.title to MP Title */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (177, 83, 1)		/* CP subject (lotus notes) to MP Title */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (178, 20, 1)		/* CP :displaytitle (basic) to MP Title */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (179, 128, 1)	/* CP ows_Title (basic) to MP Title */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (182, 4, 86)		/* CP 6 (mail) to MP MetadataAuthor */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (183, 5, 86)		/* CP #4:31 (office) to MP MetadataAuthor */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (184, 6, 86)		/* CP #4:30 (office) to MP MetadataAuthor */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (185, 136, 86)	/* CP Author (office) to MP MetadataAuthor */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (200, 138, 87)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (207, 51, 22)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (208, 52, 22)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (209, 68, 22)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (210, 81, 22)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (212, 36, 42)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (213, 37, 42)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (214, 38, 42)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (215, 39, 42)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (216, 40, 42)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (217, 41, 42)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (218, 73, 42)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (219, 78, 42)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (220, 84, 42)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (221, 137, 42)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (222, 142, 88)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (223, 26, 40)	/* CP #3:31 to MP DocSubject */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (224, 335, 40)	/* CP #3:30 to MP DocSubject */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (225, 27, 40)	/* CP ows_EMail:31 to MP DocSubject */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (226, 28, 40)	/* CP ows_EMail_x0020_:31 to MP DocSubject */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (227, 343, 40)	/* CP Subject (outsidein) to MP DocSubject */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (228, 4, 30)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (229, 5, 30)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (230, 6, 30)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (231, 7, 30)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (232, 56, 30)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (233, 136, 30)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (234, 340, 30)   /* CP Item.Sender to MP Author */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (235, 341, 30)   /* CP httpmail:fromname to MP Author */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (236, 342, 30)   /* CP Author (outsidein) to MP Author */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (237, 32, 38)	/* CP #5:31 to MP DocKeywords */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (238, 33, 38)	/* CP #5:30 to MP DocKeywords */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (239, 24, 37)	/* CP #6:31 to MP DocComments */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (240, 22, 37)	/* CP #6:30 to MP DocComments */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (241, 57, 37)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (243, 22, 4)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (244, 23, 4)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (245, 24, 4)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (246, 25, 4)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (247, 72, 4)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (248, 75, 4)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (249, 108, 4)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (250, 123, 4)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (251, 124, 4)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (252, 330, 4)	/* CP ows_Body to MP description */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (253, 42, 34)	/* CP ows_ModifiedBy to MP ModifiedBy */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (254, 43, 34)	/* CP ows_Modified_x0020_By to MP ModifiedBy */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (255, 44, 34)	/* CP #8:31 to MP ModifiedBy */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (256, 334, 34)	/* CP #8:30 to MP ModifiedBy */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (257, 339, 34)	/* CP last_saved_by to MP ModifiedBy */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (258, 45, 17)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (259, 46, 17)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (260, 47, 17)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (263, 149, 89)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (264, 150, 90)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (265, 151, 91)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (266, 152, 92)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (267, 23, 37)		/* CP comment to MP doccomments */  
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (268, 329, 24)
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (269, 58, 42)		/* CP DateTime to MP Write */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (270, 77, 42)		/* CP crawltime to MP Write */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (271, 27, 97)		/* CP ows_EMail to MP WorkEmail */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (272, 28, 97)		/* CP ows_EMail_x0020_ to MP WorkEmail */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (273, 332, 71)		/* CP DAV:contentclass (SharePoint) to MP contentclass */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (274, 106, 71)		/* CP DAV:contentclass (SharePoint) to MP contentclass */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (275, 251, 71)		/* CP DAV:contentclass (Basic) to MP contentclass */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (276, 159, 71)		/* CP Content-Class (Mail) to MP contentclass */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (277, 271, 71)		/* CP Content-class (Mail) to MP contentclass */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (278, 45, 66)		/* CP 11(Basic) to MP Site */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (279, 46, 66)		/* CP 9(Basic) to MP Site */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (280, 47, 66)		/* CP 2(Web) to MP Site */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (281, 21, 1)			/* CP fallbacktitle to MP Title */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (284, 183, 106)		/* CP ows_Full_x0020_Name to MP UserName */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (285, 184, 106) 		/* CP ows_FullName to MP UserName */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (286, 192, 107)		/* CP ows_JobTitle to MP JobTitle */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (287, 191, 107)		/* CP ows_Job_x0020_Title to MP JobTitle */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (288, 8, 108)		/* CP ows_Company to MP OrgNames */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (289, 169, 109)		/* CP ows_Cell_x0020_Phone to MP MobilePhone */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (290, 170, 109)		/* CP ows_CellPhone to MP MobilePhone */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (291, 215, 110)		/* CP ows_WorkPhone to MP WorkPhone */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (292, 210, 110)		/* CP ows_Work_x0020_Phone to MP WorkPhone */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (293, 347, 111)		/* CP 315(Sharepoint)to MP ContentSource */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (294, 208, 112)		/* CP ows_WebId to MP WebId */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (295, 348, 113)		/* CP ows_Wiki_x0020_Page_x0020_Categories:31 to MP WikiCategory */
INSERT [admin].crawledpropertiesmappings (id, crawledpropertiesid, managedpropertiesid) VALUES (296, 349, 113)		/* CP ows_Wiki_x0020_Page_x0020_Categories:4127 to MP WikiCategory */
SET IDENTITY_INSERT [admin].crawledpropertiesmappings OFF
go


-- `[admin].rankprofiles`
SET IDENTITY_INSERT [admin].rankprofiles ON
INSERT [admin].rankprofiles (id, name, isdefault, rankmodelname, stopwordthreshold, positionstopwordthreshold, qualityweight, authorityweight, queryauthorityweight, freshnessweight, freshnessresolution, freshnessmanagedpropertyid) VALUES (1, 'default', 1, 'default', 2000000, 20000000, 50, 80, 50, 100, 3, 42)
go
SET IDENTITY_INSERT [admin].rankprofiles OFF

-- `[admin].qualitycomponents`
INSERT [admin].qualitycomponents VALUES (1, 24, 0)
INSERT [admin].qualitycomponents VALUES (1, 25, 70)
INSERT [admin].qualitycomponents VALUES (1, 26, 100)
INSERT [admin].qualitycomponents VALUES (1, 27, 100)
go

-- `[admin].managedpropertyboostcomponents`
INSERT [admin].managedpropertyboostcomponents VALUES (1, 9, 'unknown format,-4000,xml document,-4000,microsoft excel,-4000')
INSERT [admin].managedpropertyboostcomponents VALUES (1, 32, 'csv,-4000,txt,-4000,msg,-4000,oft,-4000,zip,-4000,vsd,-4000,rtf,-4000')
INSERT [admin].managedpropertyboostcomponents VALUES (1, 78, 'true,-4000')
INSERT [admin].managedpropertyboostcomponents VALUES (1, 79, 'true,-4000')
go

-- `[admin].fulltextindexmappings`
INSERT [admin].fulltextindexmappings VALUES (7, 1, 1)
INSERT [admin].fulltextindexmappings VALUES (1, 3, 1)
INSERT [admin].fulltextindexmappings VALUES (3, 4, 1)
INSERT [admin].fulltextindexmappings VALUES (8, 5, 1)
INSERT [admin].fulltextindexmappings VALUES (8, 6, 1)
INSERT [admin].fulltextindexmappings VALUES (5, 7, 1)
INSERT [admin].fulltextindexmappings VALUES (4, 18, 1)
INSERT [admin].fulltextindexmappings VALUES (2, 30, 1)
INSERT [admin].fulltextindexmappings VALUES (2, 31, 1)
INSERT [admin].fulltextindexmappings VALUES (2, 34, 1)
INSERT [admin].fulltextindexmappings VALUES (5, 38, 1)
INSERT [admin].fulltextindexmappings VALUES (7, 40, 1)
INSERT [admin].fulltextindexmappings VALUES (1, 49, 1)
INSERT [admin].fulltextindexmappings VALUES (2, 86, 1)
INSERT [admin].fulltextindexmappings VALUES (2, 97, 1)

go

-- `[admin].fulltextindexrankcomponents`
INSERT [admin].fulltextindexrankcomponents VALUES (1, 1, 30, 10, 20, 30, 40, 50, 60, 140, 50)
go


-- `[admin].refiners`
SET IDENTITY_INSERT [admin].refiners ON
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (1, 1, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (2, 2, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (3, 3, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (4, 4, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (5, 5, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (6, 6, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (7, 7, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (8, 8, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (9, 9, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (10, 10, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (11, 11, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (12, 12, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (13, 13, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (14, 14, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (15, 15, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (16, 16, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (17, 17, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (18, 18, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (20, 20, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (21, 21, 0, NULL, NULL, '', 1, 4, 1440, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (22, 22, 0, NULL, NULL, '', 1024, 4, 1024, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (23, 23, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (24, 24, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (25, 25, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (26, 26, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (27, 27, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (28, 28, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (29, 29, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (30, 30, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (31, 31, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (32, 32, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (33, 33, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (34, 34, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (35, 35, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (36, 36, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (37, 37, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (38, 38, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (39, 39, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (40, 40, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (41, 41, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (42, 42, 0, NULL, NULL, '', 1, 4, 1440, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (43, 43, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (44, 44, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (45, 45, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (46, 46, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (47, 47, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (48, 48, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (49, 49, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (50, 50, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (51, 51, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (52, 52, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (53, 53, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (61, 61, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (62, 62, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (63, 63, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (64, 64, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (65, 65, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (66, 66, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (67, 67, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (68, 68, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (69, 69, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (70, 70, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (71, 71, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (72, 72, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (73, 73, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (74, 74, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (75, 75, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (76, 76, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (77, 77, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (78, 78, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (79, 79, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (80, 80, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (81, 81, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (82, 82, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (83, 83, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (84, 84, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (85, 85, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (86, 86, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (87, 87, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (88, 88, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (89, 89, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (90, 90, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (91, 91, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (92, 92, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (93, 93, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (94, 94, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (97, 97, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (98, 98, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (99, 99, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (100, 100, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (101, 101, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (103, 103, 0, NULL, NULL, '', 1, 4, 1, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (105, 105, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (106, 106, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (107, 107, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (108, 108, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (109, 109, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (110, 110, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (111, 111, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (112, 112, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
INSERT [admin].refiners (id, managedpropertiesid, algorithm, anchoring, cutoffmaxbuckets, defaultvalue, divisor, intervals, resolution, refinementtype) VALUES (113, 113, NULL, 0, 1000, '', NULL, NULL, NULL, 1)
go
SET IDENTITY_INSERT [admin].refiners OFF


/* Schema internal configs */

/* Set tokenized to delimiters for docacl=28, docaclsystemid=29, owstaxidmetadataaltagsinfo=70, owstaxid=69*/
INSERT INTO [admin].[schemainternalconfigs] ([table], [id], [name], [value], [type]) VALUES ('managedproperties' , 28, 'tokenize', 'delimiters', 0);
INSERT INTO [admin].[schemainternalconfigs] ([table], [id], [name], [value], [type]) VALUES ('managedproperties' , 29, 'tokenize', 'delimiters', 0);
INSERT INTO [admin].[schemainternalconfigs] ([table], [id], [name], [value], [type]) VALUES ('managedproperties' , 69, 'tokenize', 'delimiters', 0);
INSERT INTO [admin].[schemainternalconfigs] ([table], [id], [name], [value], [type]) VALUES ('managedproperties' , 70, 'tokenize', 'delimiters', 0);
/* Set exclusionlist for refiners companies=51, locations=52, personnames=53 */
INSERT INTO [admin].[schemainternalconfigs] ([table], [id], [name], [value], [type]) VALUES ('refiners' , 51, 'exclusionlist', 'etc\resources\tango\configuration.companiesnavigator.exclusion.xml', 0);
INSERT INTO [admin].[schemainternalconfigs] ([table], [id], [name], [value], [type]) VALUES ('refiners' , 52, 'exclusionlist', 'etc\resources\tango\configuration.locationsnavigator.exclusion.xml', 0);
INSERT INTO [admin].[schemainternalconfigs] ([table], [id], [name], [value], [type]) VALUES ('refiners' , 53, 'exclusionlist', 'etc\resources\tango\configuration.personnamesnavigator.exclusion.xml', 0);
go

/* Schema defaults */

/* Managed Property */
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'type', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'decimalprecision', '3', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'islemmatized', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'ismappable', 'true', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'sortabletype', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'summarytype', '1', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'isdefaultresult', 'true', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'maxindexsize', '1024', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'maxresultsize', '64', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'isindex', 'true', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'isseparator', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'issubstring', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'tokenize', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'isvectorize', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'isrefiner', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'isdeletable', 'true', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'ismergedcrawledproperty', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'isqueryable', 'true', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'decimalplaces', '3', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'ismapped', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'fullsortstate', 'active', 0);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'fullsortprofile', '', 0);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'fullsortlength', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'ishidden', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('managedproperties' ,'isinternal', 'false', 2);
go

/* Fulltext Index */
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexes' ,'isdefault', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexes' ,'isdeletable', 'true', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexes' ,'issubstringenabled', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexes' ,'islemmatized', 'true', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexes' ,'isphraseindexenabled', 'false', 2);
go

/* Refiners(numeric) */
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'numeric.passive', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'numeric.algorithm', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'numeric.resolution', '1', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'numeric.intervals', '4', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'numeric.divisor', '1', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'numeric.defaultvalue', '', 0);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'numeric.defaultignorevalue', '', 0);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'numeric.state', '1', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'numeric.refinementtype', '1', 1);
go

/* Refiners(string) */
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.passive', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.sortby', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.sortorder', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.filterbuckets', '100', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.filterfrequency', '1', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.cutoffmaxbuckets', '1000', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.anchoring', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.usequotes', '2', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.defaultvalue', '', 0);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.defaultignorevalue', '', 0);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.state', '1', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.matcher', '', 0);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.exclusionlist', '', 0);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'string.refinementtype', '1', 1);
go

/*Refiners (word) */
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'word.name', 'wordnavigator', 0);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'word.passive', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'word.sortby', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'word.sortorder', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'word.filterbuckets', '100', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'word.filterfrequency', '1', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'word.cutofffrequency', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'word.cutofffrequencyexceptionminibuckets', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('refiners' ,'word.cutoffmaxbuckets', '1000', 1);
go

/* Rankprofile */
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('rankprofiles' ,'authorityweight', '50', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('rankprofiles' ,'freshnessresolution', '2', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('rankprofiles' ,'freshnessweight', '0', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('rankprofiles' ,'isdefault', 'false', 2);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('rankprofiles' ,'positionstopwordthreshold', '20000000', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('rankprofiles' ,'qualityweight', '50', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('rankprofiles' ,'queryauthorityweight', '50', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('rankprofiles' ,'rankmodelname', 'default', 0);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('rankprofiles' ,'stopwordthreshold', '2000000', 1); 
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('rankprofiles' ,'authorityfieldref', 'f8', 0);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('rankprofiles' ,'queryauthorityfieldref', 'f8', 0); 
go

/* Crawled property */
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('crawledproperties' ,'ismappedtocontents', 'false', 2); 
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('crawledproperties' ,'ismultivalued', 'false', 2); 
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('crawledproperties' ,'isnameenum', 'false', 2); 
go

/*Category */
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('categories' ,'ismappedtocontents', 'false', 2); 
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('categories' ,'isnewpropertiesdiscoverable', 'true', 2); 
go

/* FulltextIndexRankComponent */
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexrankcomponents' ,'contextweight', '50', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexrankcomponents' ,'level1weight', '30', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexrankcomponents' ,'level2weight', '10', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexrankcomponents' ,'level3weight', '20', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexrankcomponents' ,'level4weight', '30', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexrankcomponents' ,'level5weight', '40', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexrankcomponents' ,'level6weight', '50', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexrankcomponents' ,'level7weight', '60', 1);
INSERT INTO [admin].[schemadefaults] ([table], [column], [value], [type]) VALUES ('fulltextindexrankcomponents' ,'proximityweight', '140', 1);  
