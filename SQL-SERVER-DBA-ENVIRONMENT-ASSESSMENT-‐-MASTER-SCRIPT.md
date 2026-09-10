/* SQL SERVER DBA ENVIRONMENT ASSESSMENT - MASTER SCRIPT
   Run sections separately in SSMS. Collect results into your Excel workbook.
   Do NOT change production settings based only on this assessment.
*/

/* 01. INSTANCE / VERSION */
SELECT GETDATE() AS CheckTime, SERVERPROPERTY('ServerName') AS ServerName,
SERVERPROPERTY('MachineName') AS MachineName, SERVERPROPERTY('InstanceName') AS InstanceName,
SERVERPROPERTY('Edition') AS Edition, SERVERPROPERTY('ProductVersion') AS ProductVersion,
SERVERPROPERTY('ProductLevel') AS ProductLevel, SERVERPROPERTY('ProductUpdateLevel') AS ProductUpdateLevel,
SERVERPROPERTY('IsClustered') AS IsClustered, SERVERPROPERTY('IsHadrEnabled') AS IsHadrEnabled, @@VERSION AS SQLVersion;

/* 02. CPU / MEMORY */
SELECT cpu_count AS LogicalCPU, hyperthread_ratio,
physical_memory_kb/1024 AS PhysicalMemory_MB, physical_memory_kb/1024/1024.0 AS PhysicalMemory_GB,
committed_kb/1024 AS CommittedMemory_MB, committed_target_kb/1024 AS CommittedTargetMemory_MB,
visible_target_kb/1024 AS VisibleTargetMemory_MB, scheduler_count FROM sys.dm_os_sys_info;

/* 03. SQL MEMORY CONFIG */
SELECT name,value AS ConfiguredValue,value_in_use AS CurrentValue,
CASE WHEN name IN ('min server memory (MB)','max server memory (MB)') THEN CAST(value_in_use/1024.0 AS DECIMAL(18,2)) END AS CurrentValue_GB
FROM sys.configurations WHERE name IN ('min server memory (MB)','max server memory (MB)');

/* 04. IMPORTANT CONFIG */
SELECT name,value,value_in_use,description FROM sys.configurations
WHERE name IN ('max server memory (MB)','min server memory (MB)','max degree of parallelism',
'cost threshold for parallelism','optimize for ad hoc workloads','backup compression default',
'remote admin connections','contained database authentication','blocked process threshold (s)','clr enabled','xp_cmdshell')
ORDER BY name;

/* 05. DATABASE INVENTORY */
SELECT @@SERVERNAME AS ServerName,d.name AS DatabaseName,d.state_desc AS DatabaseState,
d.user_access_desc AS UserAccess,d.recovery_model_desc AS RecoveryModel,d.compatibility_level AS CompatibilityLevel,
d.page_verify_option_desc AS PageVerify,d.is_auto_close_on AS AutoClose,d.is_auto_shrink_on AS AutoShrink,
d.is_read_only AS IsReadOnly,d.create_date FROM sys.databases d ORDER BY d.name;

/* 06. DATABASE SIZE */
SELECT DB_NAME(database_id) AS DatabaseName,
CAST(SUM(size)*8.0/1024 AS DECIMAL(18,2)) AS TotalSize_GB,
CAST(SUM(CASE WHEN type_desc='ROWS' THEN size ELSE 0 END)*8.0/1024 AS DECIMAL(18,2)) AS DataSize_GB,
CAST(SUM(CASE WHEN type_desc='LOG' THEN size ELSE 0 END)*8.0/1024 AS DECIMAL(18,2)) AS LogSize_GB
FROM sys.master_files GROUP BY database_id ORDER BY TotalSize_GB DESC;

/* 07. DATABASE FILES / GROWTH */
SELECT DB_NAME(mf.database_id) AS DatabaseName,mf.name AS LogicalFileName,mf.physical_name,mf.type_desc,
CAST(mf.size*8.0/1024 AS DECIMAL(18,2)) AS Size_GB,mf.is_percent_growth,
CASE WHEN mf.is_percent_growth=1 THEN CAST(mf.growth AS VARCHAR(20))+'%'
ELSE CAST(mf.growth*8.0/1024 AS VARCHAR(20))+' MB' END AS GrowthSetting
FROM sys.master_files mf ORDER BY DatabaseName,mf.type_desc,mf.name;

/* 08. AUTO SHRINK / AUTO CLOSE */
SELECT name AS DatabaseName,is_auto_close_on AS AutoClose,is_auto_shrink_on AS AutoShrink
FROM sys.databases WHERE is_auto_close_on=1 OR is_auto_shrink_on=1 ORDER BY name;

/* 09. COMPATIBILITY */
SELECT name AS DatabaseName,compatibility_level,
CASE compatibility_level WHEN 160 THEN 'SQL Server 2022' WHEN 150 THEN 'SQL Server 2019'
WHEN 140 THEN 'SQL Server 2017' WHEN 130 THEN 'SQL Server 2016' WHEN 120 THEN 'SQL Server 2014'
WHEN 110 THEN 'SQL Server 2012' WHEN 100 THEN 'SQL Server 2008/2008 R2' ELSE 'Other' END AS CompatibilityDescription
FROM sys.databases ORDER BY compatibility_level,name;

/* 10. DISK SPACE USED BY SQL FILES */
SELECT DISTINCT vs.volume_mount_point AS Drive,
CAST(vs.total_bytes/1073741824.0 AS DECIMAL(18,2)) AS Total_GB,
CAST(vs.available_bytes/1073741824.0 AS DECIMAL(18,2)) AS Free_GB,
CAST((vs.total_bytes-vs.available_bytes)*100.0/NULLIF(vs.total_bytes,0) AS DECIMAL(6,2)) AS Used_Percent
FROM sys.master_files mf CROSS APPLY sys.dm_os_volume_stats(mf.database_id,mf.file_id) vs
ORDER BY Used_Percent DESC;

/* 11. RECOVERY MODEL */
SELECT name AS DatabaseName,recovery_model_desc FROM sys.databases ORDER BY name;

/* 12. LAST SUCCESSFUL BACKUPS */
SELECT d.name AS DatabaseName,d.recovery_model_desc,
MAX(CASE WHEN bs.type='D' THEN bs.backup_finish_date END) AS LastFullBackup,
MAX(CASE WHEN bs.type='I' THEN bs.backup_finish_date END) AS LastDifferentialBackup,
MAX(CASE WHEN bs.type='L' THEN bs.backup_finish_date END) AS LastLogBackup
FROM sys.databases d LEFT JOIN msdb.dbo.backupset bs ON d.name=bs.database_name
GROUP BY d.name,d.recovery_model_desc ORDER BY d.name;

/* 13. BACKUP AGE */
SELECT d.name AS DatabaseName,d.recovery_model_desc,
MAX(CASE WHEN bs.type='D' THEN bs.backup_finish_date END) AS LastFullBackup,
DATEDIFF(HOUR,MAX(CASE WHEN bs.type='D' THEN bs.backup_finish_date END),GETDATE()) AS FullBackupAge_Hours,
MAX(CASE WHEN bs.type='I' THEN bs.backup_finish_date END) AS LastDifferentialBackup,
MAX(CASE WHEN bs.type='L' THEN bs.backup_finish_date END) AS LastLogBackup,
DATEDIFF(MINUTE,MAX(CASE WHEN bs.type='L' THEN bs.backup_finish_date END),GETDATE()) AS LogBackupAge_Minutes
FROM sys.databases d LEFT JOIN msdb.dbo.backupset bs ON d.name=bs.database_name
GROUP BY d.name,d.recovery_model_desc ORDER BY d.name;

/* 14. BACKUP HISTORY */
SELECT TOP 100 bs.database_name,bs.backup_start_date,bs.backup_finish_date,
DATEDIFF(MINUTE,bs.backup_start_date,bs.backup_finish_date) AS Duration_Minutes,
CASE bs.type WHEN 'D' THEN 'Full' WHEN 'I' THEN 'Differential' WHEN 'L' THEN 'Transaction Log'
WHEN 'F' THEN 'File/Filegroup' WHEN 'G' THEN 'Differential File' WHEN 'P' THEN 'Partial' WHEN 'Q' THEN 'Differential Partial' ELSE bs.type END AS BackupType,
CAST(bs.backup_size/1073741824.0 AS DECIMAL(18,2)) AS BackupSize_GB,bmf.physical_device_name
FROM msdb.dbo.backupset bs LEFT JOIN msdb.dbo.backupmediafamily bmf ON bs.media_set_id=bmf.media_set_id
ORDER BY bs.backup_finish_date DESC;

/* 15. BACKUP JOB FAILURES */
SELECT TOP 100 j.name AS JobName,h.run_date,h.run_time,h.run_duration,h.run_status,h.message
FROM msdb.dbo.sysjobs j JOIN msdb.dbo.sysjobhistory h ON j.job_id=h.job_id
WHERE h.step_id=0 AND h.run_status=0 AND j.name LIKE '%backup%' ORDER BY h.instance_id DESC;

/* 16. SQL AGENT JOB INVENTORY */
SELECT j.name AS JobName,j.enabled,SUSER_SNAME(j.owner_sid) AS JobOwner,j.date_created,j.date_modified,j.description
FROM msdb.dbo.sysjobs j ORDER BY j.name;

/* 17. SQL AGENT LAST RUN */
SELECT j.name AS JobName,j.enabled,msdb.dbo.agent_datetime(h.run_date,h.run_time) AS LastRunDateTime,
h.run_duration,CASE h.run_status WHEN 0 THEN 'Failed' WHEN 1 THEN 'Succeeded' WHEN 2 THEN 'Retry' WHEN 3 THEN 'Canceled' WHEN 4 THEN 'In Progress' ELSE 'Unknown' END AS LastRunStatus,h.message
FROM msdb.dbo.sysjobs j LEFT JOIN
(SELECT job_id,run_date,run_time,run_duration,run_status,message,ROW_NUMBER() OVER(PARTITION BY job_id ORDER BY instance_id DESC) rn
 FROM msdb.dbo.sysjobhistory WHERE step_id=0) h ON j.job_id=h.job_id AND h.rn=1 ORDER BY j.name;

/* 18. ALL FAILED JOBS */
SELECT TOP 100 j.name AS JobName,h.step_name,msdb.dbo.agent_datetime(h.run_date,h.run_time) AS RunDateTime,h.run_duration,h.message
FROM msdb.dbo.sysjobs j JOIN msdb.dbo.sysjobhistory h ON j.job_id=h.job_id
WHERE h.run_status=0 ORDER BY h.instance_id DESC;

/* 19. CHECKDB JOB HISTORY */
SELECT TOP 100 j.name AS JobName,h.step_name,msdb.dbo.agent_datetime(h.run_date,h.run_time) AS RunDateTime,h.run_duration,h.run_status,h.message
FROM msdb.dbo.sysjobs j JOIN msdb.dbo.sysjobhistory h ON j.job_id=h.job_id
WHERE j.name LIKE '%CHECKDB%' OR j.name LIKE '%DBCC%' ORDER BY h.instance_id DESC;

/* 20. SERVER LOGINS */
SELECT sp.name AS LoginName,sp.type_desc,sp.is_disabled,sp.create_date,sp.modify_date,sp.default_database_name,sp.is_policy_checked,sp.is_expiration_checked
FROM sys.server_principals sp WHERE sp.type IN ('S','U','G') ORDER BY sp.name;

/* 21. SYSADMIN MEMBERS */
SELECT sp.name AS LoginName,sp.type_desc,sp.is_disabled,sp.create_date,sp.modify_date
FROM sys.server_principals sp JOIN sys.server_role_members srm ON sp.principal_id=srm.member_principal_id
JOIN sys.server_principals rolep ON srm.role_principal_id=rolep.principal_id
WHERE rolep.name='sysadmin' ORDER BY sp.name;

/* 22. SERVER ROLE MEMBERSHIPS */
SELECT rolep.name AS ServerRole,memberp.name AS MemberName,memberp.type_desc,memberp.is_disabled
FROM sys.server_role_members srm JOIN sys.server_principals rolep ON srm.role_principal_id=rolep.principal_id
JOIN sys.server_principals memberp ON srm.member_principal_id=memberp.principal_id ORDER BY rolep.name,memberp.name;

/* 23. DATABASE USERS - RUN IN EACH IMPORTANT DATABASE */
-- USE YourDatabaseName;
-- SELECT DB_NAME() AS DatabaseName,dp.name AS UserName,dp.type_desc,dp.authentication_type_desc,dp.create_date,dp.modify_date
-- FROM sys.database_principals dp WHERE dp.type NOT IN ('R','A','G','C','K') ORDER BY dp.name;

/* 24. DATABASE ROLE MEMBERSHIP - RUN IN EACH IMPORTANT DATABASE */
-- SELECT DB_NAME() AS DatabaseName,member.name AS UserName,role.name AS DatabaseRole
-- FROM sys.database_role_members drm JOIN sys.database_principals role ON drm.role_principal_id=role.principal_id
-- JOIN sys.database_principals member ON drm.member_principal_id=member.principal_id ORDER BY member.name,role.name;

/* 25. DB_OWNER USERS - RUN IN EACH IMPORTANT DATABASE */
-- SELECT DB_NAME() AS DatabaseName,member.name AS UserName,role.name AS DatabaseRole
-- FROM sys.database_role_members drm JOIN sys.database_principals role ON drm.role_principal_id=role.principal_id
-- JOIN sys.database_principals member ON drm.member_principal_id=member.principal_id WHERE role.name='db_owner' ORDER BY member.name;

/* 26. ORPHANED USERS - RUN IN EACH DATABASE */
-- SELECT DB_NAME() AS DatabaseName,dp.name AS OrphanedUser FROM sys.database_principals dp
-- LEFT JOIN sys.server_principals sp ON dp.sid=sp.sid WHERE dp.authentication_type=1 AND sp.sid IS NULL
-- AND dp.name NOT IN ('guest','INFORMATION_SCHEMA','sys') ORDER BY dp.name;

/* 27. CURRENT ACTIVE REQUESTS */
SELECT r.session_id,r.blocking_session_id,DB_NAME(r.database_id) AS DatabaseName,s.login_name,s.host_name,s.program_name,
r.status,r.command,r.cpu_time,r.total_elapsed_time/1000.0 AS Elapsed_Seconds,r.reads,r.writes,r.logical_reads,r.wait_type,r.wait_time/1000.0 AS WaitTime_Seconds,t.text AS SQLText
FROM sys.dm_exec_requests r JOIN sys.dm_exec_sessions s ON r.session_id=s.session_id
CROSS APPLY sys.dm_exec_sql_text(r.sql_handle) t WHERE r.session_id<>@@SPID ORDER BY r.total_elapsed_time DESC;

/* 28. CURRENT BLOCKING */
SELECT r.session_id,r.blocking_session_id,r.status,r.command,DB_NAME(r.database_id) AS DatabaseName,r.wait_type,r.wait_time/1000.0 AS WaitTime_Seconds,
r.cpu_time,r.total_elapsed_time/1000.0 AS Elapsed_Seconds,s.login_name,s.host_name,s.program_name,t.text AS SQLText
FROM sys.dm_exec_requests r JOIN sys.dm_exec_sessions s ON r.session_id=s.session_id
CROSS APPLY sys.dm_exec_sql_text(r.sql_handle) t WHERE r.blocking_session_id<>0 ORDER BY r.wait_time DESC;

/* 29. LONG RUNNING REQUESTS (>60 seconds) */
SELECT r.session_id,DB_NAME(r.database_id) AS DatabaseName,s.login_name,s.host_name,s.program_name,r.status,r.command,r.cpu_time,
r.total_elapsed_time/1000.0 AS Elapsed_Seconds,r.reads,r.writes,r.logical_reads,r.wait_type,r.wait_time/1000.0 AS WaitTime_Seconds,t.text AS SQLText
FROM sys.dm_exec_requests r JOIN sys.dm_exec_sessions s ON r.session_id=s.session_id
CROSS APPLY sys.dm_exec_sql_text(r.sql_handle) t WHERE r.session_id<>@@SPID AND r.total_elapsed_time>=60000 ORDER BY r.total_elapsed_time DESC;

/* 30. USER CONNECTIONS */
SELECT DB_NAME(s.database_id) AS DatabaseName,s.login_name,s.host_name,s.program_name,s.status,COUNT(*) AS ConnectionCount
FROM sys.dm_exec_sessions s WHERE s.is_user_process=1
GROUP BY DB_NAME(s.database_id),s.login_name,s.host_name,s.program_name,s.status ORDER BY ConnectionCount DESC;

/* 31. WAIT STATISTICS - CUMULATIVE */
SELECT TOP 50 wait_type,waiting_tasks_count,wait_time_ms,signal_wait_time_ms,wait_time_ms-signal_wait_time_ms AS ResourceWaitTime_ms
FROM sys.dm_os_wait_stats WHERE wait_type NOT IN
('BROKER_TASK_STOP','BROKER_TO_FLUSH','CHECKPOINT_QUEUE','CLR_AUTO_EVENT','CLR_MANUAL_EVENT','LAZYWRITER_SLEEP',
'REQUEST_FOR_DEADLOCK_SEARCH','SLEEP_TASK','SLEEP_SYSTEMTASK','SQLTRACE_BUFFER_FLUSH','WAITFOR','XE_DISPATCHER_WAIT','XE_TIMER_EVENT')
ORDER BY wait_time_ms DESC;

/* 32. TEMPDB FILES */
USE tempdb;
SELECT name AS LogicalFileName,physical_name,type_desc,CAST(size*8.0/1024 AS DECIMAL(18,2)) AS Size_MB,growth,is_percent_growth
FROM sys.database_files ORDER BY type_desc,name;

/* 33. TEMPDB FILE COUNT / SIZE */
SELECT type_desc,COUNT(*) AS FileCount,CAST(MIN(size)*8.0/1024 AS DECIMAL(18,2)) AS MinSize_MB,CAST(MAX(size)*8.0/1024 AS DECIMAL(18,2)) AS MaxSize_MB
FROM sys.database_files GROUP BY type_desc;

USE master;

/* 34. TEMPDB SPACE */
SELECT SUM(user_object_reserved_page_count)*8.0/1024 AS UserObjects_MB,
SUM(internal_object_reserved_page_count)*8.0/1024 AS InternalObjects_MB,
SUM(version_store_reserved_page_count)*8.0/1024 AS VersionStore_MB,
SUM(unallocated_extent_page_count)*8.0/1024 AS FreeSpace_MB,
SUM(mixed_extent_page_count)*8.0/1024 AS MixedExtent_MB
FROM tempdb.sys.dm_db_file_space_usage;

/* 35. MEMORY CLERKS */
SELECT TOP 30 type,SUM(pages_kb)/1024 AS Memory_MB FROM sys.dm_os_memory_clerks GROUP BY type ORDER BY Memory_MB DESC;

/* 36. MEMORY PRESSURE INDICATORS */
SELECT counter_name,cntr_value FROM sys.dm_os_performance_counters
WHERE (object_name LIKE '%Memory Manager%' AND counter_name IN ('Total Server Memory (KB)','Target Server Memory (KB)'))
OR (object_name LIKE '%Buffer Manager%' AND counter_name IN ('Page life expectancy','Lazy writes/sec','Checkpoint pages/sec'))
ORDER BY object_name,counter_name;

/* 37. DATABASE FILE I/O */
SELECT DB_NAME(vfs.database_id) AS DatabaseName,mf.type_desc,mf.physical_name,vfs.num_of_reads,vfs.num_of_writes,
vfs.io_stall_read_ms,vfs.io_stall_write_ms,
CASE WHEN vfs.num_of_reads=0 THEN 0 ELSE CAST(vfs.io_stall_read_ms*1.0/vfs.num_of_reads AS DECIMAL(18,2)) END AS AvgReadLatency_ms,
CASE WHEN vfs.num_of_writes=0 THEN 0 ELSE CAST(vfs.io_stall_write_ms*1.0/vfs.num_of_writes AS DECIMAL(18,2)) END AS AvgWriteLatency_ms
FROM sys.dm_io_virtual_file_stats(NULL,NULL) vfs JOIN sys.master_files mf ON vfs.database_id=mf.database_id AND vfs.file_id=mf.file_id
ORDER BY AvgReadLatency_ms DESC;

/* 38. DATABASE LOG SPACE */
DBCC SQLPERF(LOGSPACE);

/* 39. DATABASE FILE FREE SPACE - RUN INSIDE A DATABASE */
-- USE YourDatabaseName;
-- SELECT DB_NAME() AS DatabaseName,name AS LogicalFileName,type_desc,size*8.0/1024 AS Size_MB,
-- FILEPROPERTY(name,'SpaceUsed')*8.0/1024 AS Used_MB,(size-FILEPROPERTY(name,'SpaceUsed'))*8.0/1024 AS Free_MB
-- FROM sys.database_files;

/* 40. PAGE VERIFY */
SELECT name AS DatabaseName,page_verify_option_desc AS PageVerify FROM sys.databases ORDER BY name;

/* 41. RECENT ERROR LOG ITEMS - REVIEW MANUALLY */
EXEC sys.xp_readerrorlog 0,1,N'error';
EXEC sys.xp_readerrorlog 0,1,N'failed';
EXEC sys.xp_readerrorlog 0,1,N'corrupt';

/* 42. ALWAYS ON / HA */
SELECT SERVERPROPERTY('IsHadrEnabled') AS IsHadrEnabled;
IF SERVERPROPERTY('IsHadrEnabled')=1
BEGIN
SELECT ar.replica_server_name,ars.role_desc,ars.operational_state_desc,ars.connected_state_desc,
ars.recovery_health_desc,ars.synchronization_health_desc
FROM sys.availability_replicas ar JOIN sys.dm_hadr_availability_replica_states ars ON ar.replica_id=ars.replica_id
ORDER BY ar.replica_server_name;
END;

/* 43. ALWAYS ON DATABASE HEALTH */
IF SERVERPROPERTY('IsHadrEnabled')=1
BEGIN
SELECT DB_NAME(drs.database_id) AS DatabaseName,ar.replica_server_name,ars.role_desc,
drs.synchronization_state_desc,drs.synchronization_health_desc,drs.database_state_desc,
drs.log_send_queue_size,drs.log_send_rate,drs.redo_queue_size,drs.redo_rate
FROM sys.dm_hadr_database_replica_states drs JOIN sys.availability_replicas ar ON drs.replica_id=ar.replica_id
JOIN sys.dm_hadr_availability_replica_states ars ON drs.replica_id=ars.replica_id
ORDER BY DatabaseName,ar.replica_server_name;
END;

/* 44. ALWAYS ON LISTENERS */
IF SERVERPROPERTY('IsHadrEnabled')=1
BEGIN
SELECT ag.name AS AvailabilityGroupName,agl.dns_name AS ListenerDNSName,agl.port
FROM sys.availability_group_listeners agl JOIN sys.availability_groups ag ON ag.group_id=agl.group_id;
END;

/* 45. DATABASE OWNER */
SELECT d.name AS DatabaseName,SUSER_SNAME(d.owner_sid) AS DatabaseOwner,d.recovery_model_desc,d.state_desc FROM sys.databases d ORDER BY d.name;

/* 46. SQL SERVER STARTUP TIME */
SELECT sqlserver_start_time,DATEDIFF(DAY,sqlserver_start_time,GETDATE()) AS DaysSinceStartup FROM sys.dm_os_sys_info;

/* 47. ACTIVE TRANSACTIONS */
SELECT at.transaction_id,at.transaction_begin_time,DATEDIFF(MINUTE,at.transaction_begin_time,GETDATE()) AS TransactionAge_Minutes,
st.session_id,DB_NAME(dt.database_id) AS DatabaseName,s.login_name,s.host_name,s.program_name
FROM sys.dm_tran_active_transactions at JOIN sys.dm_tran_session_transactions st ON at.transaction_id=st.transaction_id
LEFT JOIN sys.dm_tran_database_transactions dt ON at.transaction_id=dt.transaction_id LEFT JOIN sys.dm_exec_sessions s ON st.session_id=s.session_id
ORDER BY at.transaction_begin_time;

/* 48. TOP QUERIES BY CPU FROM PLAN CACHE */
SELECT TOP 50 qs.total_worker_time/1000 AS TotalCPU_ms,qs.execution_count,
qs.total_worker_time/NULLIF(qs.execution_count,0)/1000 AS AvgCPU_ms,qs.total_elapsed_time/1000 AS TotalElapsed_ms,
qs.total_logical_reads,qs.total_logical_writes,DB_NAME(st.dbid) AS DatabaseName,st.text AS SQLText
FROM sys.dm_exec_query_stats qs CROSS APPLY sys.dm_exec_sql_text(qs.sql_handle) st ORDER BY qs.total_worker_time DESC;

/* 49. TOP QUERIES BY LOGICAL READS */
SELECT TOP 50 qs.total_logical_reads,qs.execution_count,qs.total_logical_reads/NULLIF(qs.execution_count,0) AS AvgLogicalReads,
qs.total_worker_time/1000 AS TotalCPU_ms,DB_NAME(st.dbid) AS DatabaseName,st.text AS SQLText
FROM sys.dm_exec_query_stats qs CROSS APPLY sys.dm_exec_sql_text(qs.sql_handle) st ORDER BY qs.total_logical_reads DESC;

/* 50. TOP QUERIES BY ELAPSED TIME */
SELECT TOP 50 qs.total_elapsed_time/1000 AS TotalElapsed_ms,qs.execution_count,
qs.total_elapsed_time/NULLIF(qs.execution_count,0)/1000 AS AvgElapsed_ms,qs.total_worker_time/1000 AS TotalCPU_ms,
DB_NAME(st.dbid) AS DatabaseName,st.text AS SQLText
FROM sys.dm_exec_query_stats qs CROSS APPLY sys.dm_exec_sql_text(qs.sql_handle) st ORDER BY qs.total_elapsed_time DESC;

/* 51. QUERY STORE STATUS */
SELECT name AS DatabaseName,is_query_store_on,desired_state_desc,actual_state_desc,readonly_reason FROM sys.databases ORDER BY name;

/* 52. DATABASES NOT ONLINE */
SELECT name AS DatabaseName,state_desc,recovery_model_desc FROM sys.databases WHERE state_desc<>'ONLINE' ORDER BY name;

/* 53. FULL RECOVERY WITHOUT RECENT LOG BACKUP - 60 MIN THRESHOLD */
SELECT d.name AS DatabaseName,d.recovery_model_desc,
MAX(CASE WHEN bs.type='L' THEN bs.backup_finish_date END) AS LastLogBackup,
DATEDIFF(MINUTE,MAX(CASE WHEN bs.type='L' THEN bs.backup_finish_date END),GETDATE()) AS LogBackupAge_Minutes
FROM sys.databases d LEFT JOIN msdb.dbo.backupset bs ON d.name=bs.database_name
WHERE d.recovery_model_desc='FULL' GROUP BY d.name,d.recovery_model_desc
HAVING MAX(CASE WHEN bs.type='L' THEN bs.backup_finish_date END) IS NULL
OR MAX(CASE WHEN bs.type='L' THEN bs.backup_finish_date END)<DATEADD(MINUTE,-60,GETDATE())
ORDER BY LogBackupAge_Minutes DESC;

/* 54. FULL BACKUP OLDER THAN 48 HOURS - ADJUST TO COMPANY POLICY */
SELECT d.name AS DatabaseName,d.recovery_model_desc,
MAX(CASE WHEN bs.type='D' THEN bs.backup_finish_date END) AS LastFullBackup
FROM sys.databases d LEFT JOIN msdb.dbo.backupset bs ON d.name=bs.database_name
GROUP BY d.name,d.recovery_model_desc
HAVING MAX(CASE WHEN bs.type='D' THEN bs.backup_finish_date END) IS NULL
OR MAX(CASE WHEN bs.type='D' THEN bs.backup_finish_date END)<DATEADD(HOUR,-48,GETDATE())
ORDER BY d.name;

/* 55. QUICK RED FLAG: AUTO SHRINK */
SELECT name AS DatabaseName FROM sys.databases WHERE is_auto_shrink_on=1;

/* 56. QUICK RED FLAG: EXCESSIVE SYSADMIN - REVIEW, DO NOT DELETE */
SELECT sp.name AS LoginName,sp.type_desc,sp.is_disabled
FROM sys.server_principals sp JOIN sys.server_role_members srm ON sp.principal_id=srm.member_principal_id
JOIN sys.server_principals rolep ON srm.role_principal_id=rolep.principal_id WHERE rolep.name='sysadmin' ORDER BY sp.name;

/* END
   Suggested Excel sheets:
   Environment Inventory | Server Health | Database Health | Backup & Restore
   HA/DR | Security | SQL Agent Jobs | Performance | Capacity Planning
   Issues & Actions | Daily DBA Checks

   DO NOT automatically shrink files, rebuild all indexes, change MAXDOP,
   change memory, alter recovery models, add TempDB files, kill blockers,
   disable logins, or remove permissions. Baseline first and use change control.
*/
