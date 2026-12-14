try {
 & "$PSScriptRoot\server.ps1" *>> "$PSScriptRoot\nhat-ky.log"
} catch {
 Add-Type -AssemblyName System.Windows.Forms
 [void][Windows.Forms.MessageBox]::Show(('Không mở được Sổ phiếu cân. '+$_.Exception.Message+"`nChị chạy Chan-doan.cmd để xem chi tiết."),'Sổ phiếu cân')
}
