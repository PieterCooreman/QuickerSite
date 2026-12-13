
<!-- #include file="uploaderCLS.asp" --><%
'==========================================================================================
' uploader214.asp - HARDENED 2026-12-13
' Self-contained drop-in replacement: no changes needed in any other file.
' Changes versus the original:
'  1. Requires a logged-in backsite admin session (same check as assetmanager/security.asp).
'  2. The request must come from the same ASP session that opened bs_multifileupload.asp
'     (no more trust in the spoofable X-Forwarded-For header).
'  3. The upload folder must lie inside the userfiles folder; ".." is refused.
'  4. Extension allowlist, checked BEFORE anything is written to disk.
'     Scripts (asp, aspx, asa, cer, config, ...) and htm/html/js/svg/xml are refused.
'==========================================================================================
Response.CacheControl = "no-cache"
Response.Expires = -1

dim qsUplCustID, qsUplBase, qsUplFolder, qsUplAllowed, qsUplItem, qsUplExt, qsUplName

'1. admin session (main admin or second admin)
qsUplCustID = Application("QS_CMS_iCustomerID")
if not (Session(qsUplCustID & "isAUTHENTICATED") = true or Session(qsUplCustID & "isAUTHENTICATEDSecondAdmin") = true) then QSUPL_deny

'2. same session as the one that opened bs_multifileupload.asp
if cstr(application("sessionID")) = "" then QSUPL_deny
if cstr(Session.SessionID) <> cstr(application("sessionID")) then QSUPL_deny
if cstr(request.querystring("sId")) <> cstr(Session.SessionID) then QSUPL_deny

'3. target folder must be inside the userfiles folder
qsUplFolder = cstr(application("mupath"))
qsUplBase = cstr(Application("QS_CMS_C_VIRT_DIR") & Application("QS_CMS_userfiles"))
if qsUplFolder = "" or qsUplBase = "" then QSUPL_deny
if instr(qsUplFolder, "..") > 0 or instr(qsUplFolder, ":") > 0 or instr(qsUplFolder, "\") > 0 then QSUPL_deny
if lcase(left(qsUplFolder, len(qsUplBase))) <> lcase(qsUplBase) then QSUPL_deny

'4. extension allowlist - checked before saving
qsUplAllowed = "|jpg|jpeg|png|gif|webp|bmp|pdf|doc|docx|xls|xlsx|ppt|pptx|txt|csv|rtf|zip|rar|mp3|mp4|wav|ogg|webm|"

dim UploadifyObject
Set UploadifyObject = New Uploader
UploadifyObject.Upload
for each qsUplItem in UploadifyObject.UploadedFiles.Items
	qsUplName = cstr(qsUplItem.FileName)
	qsUplExt = ""
	if instrrev(qsUplName, ".") > 0 then qsUplExt = lcase(mid(qsUplName, instrrev(qsUplName, ".") + 1))
	'refuse: no extension, not in allowlist, names with ";" or trailing dot/space (Windows/IIS tricks)
	if qsUplExt = "" or instr(qsUplAllowed, "|" & qsUplExt & "|") = 0 or instr(qsUplName, ";") > 0 or right(qsUplName, 1) = "." or right(qsUplName, 1) = " " then
		set UploadifyObject = nothing
		QSUPL_deny
	end if
next

UploadifyObject.Save(Server.MapPath(qsUplFolder))
set UploadifyObject = nothing
Response.Write("<HTML><HEAD></HEAD><BODY></BODY></HTML>")

sub QSUPL_deny
	Response.Clear
	Response.Status = "403 Forbidden"
	Response.End
end sub
%>
