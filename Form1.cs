using DoAn1.Mordel;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.Entity;  
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace DoAn1
{
    public partial class frmDonHang : Form

    {
        private QLGHcontext db = new QLGHcontext();
        public frmDonHang()
        {
            InitializeComponent();
        }
        private void LoadDanhSachDonHang()
        {
            var donHangsRaw = db.DONHANGs.Include(d => d.KHACHHANG).Include(d => d.NHANVIENGIAOHANG).ToList(); // thực thi truy vấn SQL
            // Xử lý dữ liệu hiển thị trong bộ nhớ C#
            var donHangs = donHangsRaw.Select(d => new
            {
                d.MaDH,
                NguoiDat = d.KHACHHANG != null ? d.KHACHHANG.HoTen : "Không xác định",
                d.NgayDat,
                d.DiaChiGiao,
                NguoiGiao = d.NHANVIENGIAOHANG != null ? d.NHANVIENGIAOHANG.HoTenNV : "Chưa gán",
                d.TongTien,
                d.TrangThai,
                d.MaNV 
            }).ToList();

            //Gán vào DataGridView
            dgvDSDH.DataSource = donHangs;
        }

        private void frmDonHang_Load(object sender, EventArgs e)
        {
            cmbTrangThai.Items.AddRange(new string[] {
                "Đang xử lý",
                "Đang giao",
                "Hoàn thành",
                "Đã huỷ"
            });
            printDocument1.PrintPage += printDocument1_PrintPage;
            LoadDanhSachDonHang();
        }
        private void LoadNhanVienToanBo()
        {
            using (var context = new QLGHcontext())
            {
                var list = context.NHANVIENGIAOHANGs
                    .Select(nv => new
                    {
                        nv.MaNV,
                        TenHienThi = nv.HoTenNV // Chỉ hiển thị tên
                    })
                    .ToList();

                cmbNguoiG.DataSource = list;
                cmbNguoiG.DisplayMember = "TenHienThi";
                cmbNguoiG.ValueMember = "MaNV";
            }
        }
        private void btnXoa_Click(object sender, EventArgs e)
        {
            string maDH = txtMaDH.Text.Trim(); 

            if (string.IsNullOrEmpty(maDH))
            {
                MessageBox.Show("Vui lòng chọn đơn hàng cần xóa!");
                return;
            }

            DialogResult result = MessageBox.Show("Bạn có chắc chắn muốn xóa đơn hàng này không?", "Xác nhận xóa",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.No)
            {
                return;
            }
            try
            {
                using (var context = new QLGHcontext())
                {
                    var donHang = context.DONHANGs.FirstOrDefault(d => d.MaDH == maDH);
                    if (donHang == null)
                    {
                        MessageBox.Show("Không tìm thấy đơn hàng để xóa!");
                        return;
                    }
                    context.DONHANGs.Remove(donHang);
                    context.SaveChanges();

                    MessageBox.Show("Xóa đơn hàng thành công!");
                    LoadDanhSachDonHang();
                    txtMaDH.Clear(); // Xóa sau khi xóa
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi xóa đơn hàng: " + ex.Message);
            }
        }

        private void btnTim_Click(object sender, EventArgs e)
        {
            string maDH = txtTim.Text.Trim();

            if (string.IsNullOrEmpty(maDH))
            {
                MessageBox.Show("Vui lòng nhập mã đơn hàng!");
                LoadDanhSachDonHang();
                return;
            }

            using (var context = new QLGHcontext())
            {
                var donHang = context.DONHANGs.FirstOrDefault(d => d.MaDH == maDH);

                if (donHang != null)
                {
                    // Tạo danh sách 1 phần tử để gán vào DataGridView
                    var result = new[]
                    {
                new
                {
                    donHang.MaDH,
                    NguoiDat = context.KHACHHANGs
                                 .Where(kh => kh.MaKH == donHang.MaKH)
                                 .Select(kh => kh.HoTen)
                                 .FirstOrDefault() ?? "Không xác định",
                    donHang.NgayDat,
                    donHang.DiaChiGiao,
                    NguoiGiao = donHang.MaNV != null
                        ? context.NHANVIENGIAOHANGs
                            .Where(nv => nv.MaNV == donHang.MaNV)
                            .Select(nv => nv.HoTenNV)
                            .FirstOrDefault() ?? "Chưa gán"
                        : "Chưa gán",
                    donHang.TongTien,
                    donHang.TrangThai
                }
            }.ToList();

                    dgvDSDH.DataSource = result;
                }
                else
                {
                    MessageBox.Show("Không tìm thấy đơn hàng!");
                    dgvDSDH.DataSource = null;
                }
            }
        }
        private void tạoĐơnHàngToolStripMenuItem_Click(object sender, EventArgs e)
        {
            using (var frmTao = new TaoDH())
            {
                if (frmTao.ShowDialog() == DialogResult.OK)
                {
                    LoadDanhSachDonHang(); 
                }
            }
        }
        private void btnThoat_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }
        private void dgvDSDH_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            var row = dgvDSDH.Rows[e.RowIndex];
            string maDH = row.Cells["MaDH"].Value?.ToString();
            string trangThai = row.Cells["TrangThai"].Value?.ToString();
            string maNV = row.Cells["MaNV"].Value?.ToString();
            string diaChi = row.Cells["DiaChiGiao"].Value?.ToString();
            object ngayDatObj = row.Cells["NgayDat"].Value;

            if (!string.IsNullOrEmpty(maDH))
            {
                txtMaDH.Text = maDH;
                if (!string.IsNullOrEmpty(trangThai))
                {
                    cmbTrangThai.SelectedItem = trangThai;
                }

                
                LoadNhanVienToanBo();

                if (!string.IsNullOrEmpty(maNV))
                {
                    cmbNguoiG.SelectedValue = maNV;
                }
                else
                {
                    cmbNguoiG.SelectedIndex = -1;
                }
                txtDC.Text = diaChi ?? "";

                // HIỂN THỊ NGÀY ĐẶT
                if (ngayDatObj != null && DateTime.TryParse(ngayDatObj.ToString(), out DateTime ngayDat))
                {
                    dtpNgayD.Value = ngayDat;
                }
                else
                {
                    dtpNgayD.Value = DateTime.Now; 
                }
            }
        }

        private void btnCapNhat_Click(object sender, EventArgs e)
        {
            string maDH = txtMaDH.Text.Trim();
            string trangThaiMoi = cmbTrangThai.SelectedItem?.ToString();
            string maNVMoi = cmbNguoiG.SelectedValue?.ToString();
            string diaChiMoi = txtDC.Text.Trim(); 
            DateTime ngayDatMoi = dtpNgayD.Value;

            if (string.IsNullOrEmpty(maDH))
            {
                MessageBox.Show("Vui lòng chọn đơn hàng!");
                return;
            }

            var donHang = db.DONHANGs.FirstOrDefault(d => d.MaDH == maDH);
            if (donHang == null)
            {
                MessageBox.Show("Không tìm thấy đơn hàng!");
                return;
            }

            // Kiểm tra NV mới có đang bận không
            if (!string.IsNullOrEmpty(maNVMoi) && maNVMoi != donHang.MaNV)
            {
                var nvMoi = db.NHANVIENGIAOHANGs.FirstOrDefault(nv => nv.MaNV == maNVMoi);
                if (nvMoi != null && nvMoi.TrangThai == "off")
                {
                    MessageBox.Show($"Nhân viên {nvMoi.HoTenNV} đang bận. Vui lòng chọn nhân viên khác!");
                    return;
                }
            }
            // Cập nhật trạng thái đơn hàng
            if (!string.IsNullOrEmpty(trangThaiMoi))
            {
                donHang.TrangThai = trangThaiMoi;
            }
            // Cập nhật nhân viên giao hàng
            if (!string.IsNullOrEmpty(maNVMoi))
            {
                donHang.MaNV = maNVMoi;
            }
            if (!string.IsNullOrEmpty(diaChiMoi))
            {
                donHang.DiaChiGiao = diaChiMoi;
            }

            //  CẬP NHẬT NGÀY ĐẶT
            donHang.NgayDat = ngayDatMoi;
            // Cập nhật trạng thái nhân viên
            if (!string.IsNullOrEmpty(maNVMoi))
            {
                var nv = db.NHANVIENGIAOHANGs.FirstOrDefault(n => n.MaNV == maNVMoi);
                if (nv != null)
                {
                    if (donHang.TrangThai == "Đang giao")
                        nv.TrangThai = "off";
                    else if (donHang.TrangThai == "Hoàn thành" || donHang.TrangThai == "Đã huỷ")
                        nv.TrangThai = "Rảnh";
                }
            }
            db.SaveChanges(); // Lưu đúng context

            MessageBox.Show("Cập nhật thành công!");
            LoadDanhSachDonHang(); // DGV cập nhật đúng
        }

        private void thoátToolStripMenuItem_Click(object sender, EventArgs e)
        {
            btnThoat_Click(sender, e);
        }
        private DONHANG InDH = null;

        private void inHóaĐơnToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string maDH = txtMaDH.Text.Trim();
            if (string.IsNullOrEmpty(maDH))
            {
                MessageBox.Show("Vui lòng chọn đơn hàng để in!");
                return;
            }

            using (var context = new QLGHcontext())
            {
                InDH = context.DONHANGs
                    .Include(d => d.CHITIETDONHANGs)
                    .FirstOrDefault(d => d.MaDH == maDH);
            }

            if (InDH == null)
            {
                MessageBox.Show("Không tìm thấy đơn hàng!");
                return;
            }
            printPreviewDialog1.Document = printDocument1; // Gắn document
            // Mở xem trước khi in
            printPreviewDialog1.ShowDialog();
        }

        private void xuấtExcelToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (dgvDSDH.Rows.Count == 0)
            {
                MessageBox.Show("Không có dữ liệu để xuất!");
                return;
            }

            try
            {
                Microsoft.Office.Interop.Excel.Application excel = new Microsoft.Office.Interop.Excel.Application();
                excel.Visible = false;
                Microsoft.Office.Interop.Excel.Workbook workbook = excel.Workbooks.Add();
                Microsoft.Office.Interop.Excel.Worksheet worksheet = workbook.ActiveSheet;

                // Ghi tiêu đề cột
                for (int i = 0; i < dgvDSDH.Columns.Count; i++)
                {
                    worksheet.Cells[1, i + 1] = dgvDSDH.Columns[i].HeaderText;
                }

                // Ghi dữ liệu
                for (int i = 0; i < dgvDSDH.Rows.Count; i++)
                {
                    for (int j = 0; j < dgvDSDH.Columns.Count; j++)
                    {
                        worksheet.Cells[i + 2, j + 1] = dgvDSDH.Rows[i].Cells[j].Value?.ToString();
                    }
                }

                // Lưu file
                SaveFileDialog saveFileDialog = new SaveFileDialog();
                saveFileDialog.Filter = "Excel files (*.xlsx)|*.xlsx";
                saveFileDialog.FileName = "DanhSachDonHang.xlsx";

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    workbook.SaveAs(saveFileDialog.FileName);
                    workbook.Close();
                    excel.Quit();
                    MessageBox.Show("Xuất Excel thành công!");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi xuất Excel: " + ex.Message);
            }
        }
        private void printDocument1_PrintPage(object sender, System.Drawing.Printing.PrintPageEventArgs e)
        {
            Graphics g = e.Graphics;
            Font font = new Font("Arial", 12);
            float yPos = 50;
            float xPos = 50;
            // Tiêu đề
            g.DrawString("HÓA ĐƠN GIAO HÀNG", new Font("Arial", 16, FontStyle.Bold), Brushes.Black, xPos, yPos);
            yPos += 40;
            decimal tongTienTinhLai = InDH.CHITIETDONHANGs.Sum(ct => ct.ThanhTien);
            // Thông tin đơn hàng
            g.DrawString($"Mã đơn: {InDH.MaDH}", font, Brushes.Black, xPos, yPos);
            yPos += 20;
            g.DrawString($"Ngày đặt: {InDH.NgayDat:dd/MM/yyyy}", font, Brushes.Black, xPos, yPos);
            yPos += 20;
            g.DrawString($"Địa chỉ giao: {InDH.DiaChiGiao}", font, Brushes.Black, xPos, yPos);
            yPos += 20;
            g.DrawString($"Trạng thái: {InDH.TrangThai}", font, Brushes.Black, xPos, yPos);
            yPos += 20;
            g.DrawString($"Tổng tiền: {InDH.TongTien:N0} ₫", font, Brushes.Black, xPos, yPos);
            yPos += 30;

            // Thông tin khách hàng
            using (var context = new QLGHcontext())
            {
                var kh = context.KHACHHANGs.FirstOrDefault(k => k.MaKH == InDH.MaKH);
                if (kh != null)
                {
                    g.DrawString($"Khách hàng: {kh.HoTen}", font, Brushes.Black, xPos, yPos);
                    yPos += 20;
                    g.DrawString($"SĐT: {kh.SDT}", font, Brushes.Black, xPos, yPos);
                }
            }
            yPos += 20;

            // Chi tiết đơn hàng
            g.DrawString("Chi tiết đơn hàng:", new Font("Arial", 12, FontStyle.Bold), Brushes.Black, xPos, yPos);
            yPos += 20;

            foreach (var ct in InDH.CHITIETDONHANGs)
            {
                string line = $"- {ct.TenHang} x{ct.SoLuong} | {ct.DonGia:N0} ₫ | Thành tiền: {ct.ThanhTien:N0} ₫";
                g.DrawString(line, font, Brushes.Black, xPos, yPos);
                yPos += 20;
            }
        }

        private void thôngKêToolStripMenuItem_Click(object sender, EventArgs e)
        {
            frmThongke tke = new frmThongke();
            tke.Hide();
            tke.ShowDialog();
        }
    }
}
