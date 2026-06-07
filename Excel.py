from PyQt6.QtWidgets import QApplication, QMainWindow, QMessageBox, QFileDialog
from PyQt6.QtGui     import QPixmap, QIcon, QDesktopServices
from PyQt6.QtCore    import Qt, QUrl
from PyQt6           import uic

import openpyxl
import sys
import os

class Excel(QMainWindow):

    # === Variables ======================================================================================= #

    input_path = ''
    output_directory = ''
    
    data = []
    sheets = []

    # === Initializes ===================================================================================== #

    def __init__(self):
        super().__init__()
        uic.loadUi('./ui/Excel.ui', self)
        self.set_icons_and_titles()
        
        self.setAcceptDrops(True)
        
        self.Convert.clicked.connect(self.start_process)

    # === Set Icons and Titles in Windows ================================================================= #

    def set_icons_and_titles(self):
        self.setFixedSize(552, 251)
        self.setWindowTitle('Excel Converter')
        self.setWindowIcon(QIcon('./assets/Excel.png'))

        self.Input_Icon.setPixmap(QPixmap('./assets/Loading.png'))
        self.Output_Icon.setPixmap(QPixmap('./assets/Loading.png'))
        self.Drop_Zone.setPixmap(QPixmap('./assets/Import.png'))
        self.Convert.setIcon(QIcon('./assets/Convert.png'))

    # === Drag and Drop =================================================================================== #

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
    
    def dropEvent(self, event):
        urls = event.mimeData().urls()
        if urls:
            file_path = urls[0].toLocalFile()
            self.process_file(file_path)

    # === QMessageBox ===================================================================================== #

    def show_message(self, title, text, icon):
        msg = QMessageBox(self)
        msg.setWindowTitle(title)
        msg.setText(text)
        msg.setIconPixmap(QPixmap(icon).scaled(64, 64))
        msg.setWindowIcon(QIcon('./assets/Excel.png'))
        msg.exec()
        return msg
    
    # === Process Process ================================================================================= #

    def process_file(self, file_path):
        if not os.path.exists(file_path):
            QMessageBox.warning(self, 'Error', 'File does not exist!')
            return
        
        ext = os.path.splitext(file_path)[1].lower()
        
        if ext in ['.xlsx', '.xls']:
            filename = os.path.basename(file_path)
            self.Input_Filename.setText(filename)
            self.input_path = file_path
            
            self.Input_Icon.setPixmap(QPixmap('./assets/Excel.png'))
            self.Output_Icon.setPixmap(QPixmap('./assets/Folder.png'))

            desktop_path = os.path.join(os.path.expanduser('~'), 'Desktop')
            self.output_directory = desktop_path
            self.Output_Dir.setText(desktop_path)

            self.show_message (
                'Excel File Loaded',
                f'Excel file loaded successfully: {filename}',
                './assets/OK.png'
            )

        else:
            self.show_message (
                'Invalid File Type',
                'Please only drag Excel files with .xlsx or .xls extension!',
                './assets/Error.png'
            )
    
    # === Start The Conversion Process ==================================================================== #

    def start_process(self):

        # === Check Input/Output Fields =================================================================== #

        if not self.input_path:
            self.show_message (
                'Missing File',
                'Please drag an Excel file first!',
                './assets/Error.png'
            )
            return
        
        self.output_directory = self.Output_Dir.text().rstrip('/\\') + '/'
        if not os.path.exists(self.output_directory):
            os.mkdir(self.output_directory)

        if not os.path.isfile(self.input_path):
            self.show_message(
                'File Not Found',
                'Excel file not found!\nPlease make sure the file exists and try again.',
                './assets/Error.png'
            )
            return

        if self.output_directory == '/':
            self.show_message (
                'No Destination',
                'No destination path selected.\nPlease enter a folder path to save the file.',
                './assets/Error.png'
            )
            return

        # === Read Excel File Data ======================================================================== #

        workbook = openpyxl.load_workbook(self.input_path)
        sheets = workbook.sheetnames

        data = [
            [
                [str(cell) if cell is not None else '' for cell in row]
                for row in sheet.iter_rows(values_only=True)
            ]
            for sheet in workbook.worksheets
        ]

        # === Creating a Table For Each Sheet ============================================================= #

        logs = ''
        log_index = 1
        for sheet_index, matrix in enumerate(data):
            chars_1 = ['├', '┤', '─', '│', '└', '┘', '┌', '┐', '┼', '┴', '┬']
            #chars_2 = ['╠', '╣', '═', '║', '╚', '╝', '╔', '╗', '╬', '╩', '╦']

            border = []
            word_length = []
            final_table = []

            begin = ''
            middle_one = ''
            middle_two = ''
            end = ''
            temp = ''

            word_length = [0] * len(matrix[0])

            # === Find The Largest Word In Each Row ======================================================= #

            for row in matrix:
                index = 0
                for word in row:
                    word_length[index] = max(word_length[index], len(word))
                    index += 1
            
            # === Creating A Table (First Step) =========================================================== #

            chars = ['+']
            for length in word_length:
                for _ in range(0, length + 4):
                    chars.append(chars_1[2])
                chars.append('+')

            temp = ''.join(chars)

            begin = temp
            begin = begin.replace('+', chars_1[10])
            begin = chars_1[6] + begin[1:-1] + chars_1[7]

            middle_one = temp
            middle_one = middle_one.replace('+', chars_1[8])
            middle_one = chars_1[0] + middle_one[1:-1] + chars_1[1]

            middle_two = temp
            middle_two = middle_two.replace('+', chars_1[3])
            middle_two = middle_two.replace(chars_1[2], ' ')
            middle_two = chars_1[3] + middle_two[1:-1] + chars_1[3]

            end = temp
            end = end.replace('+', chars_1[9])
            end = chars_1[4] + end[1:-1] + chars_1[5]

            # === Finding The Boundary Position Between Words ============================================= # 

            for index in range(0, len(begin)):
                if begin[index] == chars_1[6] or \
                    begin[index] == chars_1[7] or \
                    begin[index] == chars_1[10]:
                    border.append(index)

            # === Creating A Table (Second Step) ========================================================== #
            
            final_table.append(begin)

            for row in matrix:
                chars = list(middle_two)
                for col_idx, word in enumerate(row):

                    start_pos = int((border[col_idx] + border[col_idx + 1]) / 2 - len(word) / 2 + 1)
                    
                    for i, ch in enumerate(word):
                        chars[start_pos + i] = ch
                
                final_table.append(''.join(chars))
                final_table.append(middle_one)

            final_table.pop()
            final_table.append(end)

            # === Write Table in The File ================================================================= #

            with open(f'{self.output_directory + sheets[sheet_index]}.txt', 'w', encoding='utf-8') as f:
                for row in final_table:
                    f.write(row + '\n')
            
            logs = logs + '\n' + f'{log_index}) File "{self.output_directory + sheets[sheet_index]}.txt" saved successfully.\n'
            log_index += 1

        self.show_message (
            'Export Successful',
            logs,
            './assets/OK.png'
        )

        QDesktopServices.openUrl(QUrl.fromLocalFile(self.output_directory))

# === Main ================================================================================================ #

if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = Excel()
    window.show()
    sys.exit(app.exec())

# === End ================================================================================================= #
