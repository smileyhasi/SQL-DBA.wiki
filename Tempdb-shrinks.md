
Put the database in simple recovery mode and do it

CHECKPOINT;
GO
DBCC DROPCLEANBUFFERS;
GO

DBCC FREESYSTEMCACHE ('ALL');
GO

DBCC FREESESSIONCACHE;
GO
DBCC SHRINKFILE (tempdev, 20480);   --- New file size in MB
GO


-------- configured  temp DB size------
SELECT 
name, file_id, type_desc, size * 8 / 1024 [TempdbSizeInMB]
FROM sys.master_files
WHERE DB_NAME(database_id) = 'tempdb'
ORDER BY type_desc DESC, file_id 
GO

---current Sizeof tempdb--------
SELECT 
name, file_id, type_desc, size * 8 / 1024 [TempdbSizeInMB]
FROM tempdb.sys.database_files 


------

SELECT 
name, file_id, type_desc, SUM(size) * 8.0 / 1024.0 / 1024.0 AS SizeInGB
FROM sys.master_files
WHERE DB_NAME(database_id) = 'tempdb'
ORDER BY type_desc DESC, file_id