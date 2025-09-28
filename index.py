import sys
import os
import datetime
import MySQLdb
from PyQt5.QtCore import *
from PyQt5.QtGui import *
from PyQt5.QtWidgets import *
from PyQt5.uic import loadUiType
from xlrd import *
from xlsxwriter import *

# Base directory (to avoid FileNotFoundError issues)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Load UI files with absolute paths
ui, _ = loadUiType(os.path.join(BASE_DIR, "library.ui"))
login, _ = loadUiType(os.path.join(BASE_DIR, "login.ui"))

class Login(QWidget, login):
    def __init__(self):
        QWidget.__init__(self)
        self.setupUi(self)
        self.pushButton.clicked.connect(self.Handel_Login)

        # Load CSS theme safely
        try:
            with open(os.path.join(BASE_DIR, "themes", "darkorange.css"), 'r') as f:
                style = f.read()
            self.setStyleSheet(style)
        except FileNotFoundError:
            print("Theme file not found, using default styling")

    def Handel_Login(self):
        try:
            # âš ï¸ Change credentials if needed
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            username = self.lineEdit.text()
            password = self.lineEdit_2.text()

            sql = ''' SELECT * FROM users'''
            self.cur.execute(sql)
            data = self.cur.fetchall()
            for row in data:
                if username == row[1] and password == row[3]:
                    print('user match')
                    self.window2 = MainApp()
                    self.close()
                    self.window2.show()
                    return
            self.label.setText('Make Sure You Entered Your Username And Password Correctly')
        except Exception as e:
            print(f"Login error: {e}")
            self.label.setText('Database connection error')


class MainApp(QMainWindow, ui):
    def __init__(self):
        QMainWindow.__init__(self)
        self.setupUi(self)
        self.Handel_UI_Changes()
        self.Handel_Buttons()
        self.Dark_Orange_Theme()

        self.Show_Author()
        self.Show_Category()
        self.Show_Publisher()
        self.Show_Category_Combobox()
        self.Show_Author_Combobox()
        self.Show_Publisher_Combobox()
        self.Show_All_Clients()
        self.Show_All_Books()
        self.Show_All_Operations()

    def Handel_UI_Changes(self):
        self.Hiding_Themes()
        self.tabWidget.tabBar().setVisible(False)

    def Handel_Buttons(self):
        self.pushButton_5.clicked.connect(self.Show_Themes)
        self.pushButton_17.clicked.connect(self.Hiding_Themes)

        self.pushButton.clicked.connect(self.Open_Day_To_Day_Tab)
        self.pushButton_2.clicked.connect(self.Open_Books_Tab)
        self.pushButton_26.clicked.connect(self.Open_CLients_Tab)
        self.pushButton_3.clicked.connect(self.Open_Users_Tab)
        self.pushButton_4.clicked.connect(self.Open_Settings_Tab)

        self.pushButton_7.clicked.connect(self.Add_New_Book)
        self.pushButton_9.clicked.connect(self.Search_Books)
        self.pushButton_8.clicked.connect(self.Edit_Books)
        self.pushButton_10.clicked.connect(self.Delete_Books)

        self.pushButton_14.clicked.connect(self.Add_Category)
        self.pushButton_15.clicked.connect(self.Add_Author)
        self.pushButton_16.clicked.connect(self.Add_Publisher)

        self.pushButton_11.clicked.connect(self.Add_New_User)
        self.pushButton_12.clicked.connect(self.Login)
        self.pushButton_13.clicked.connect(self.Edit_User)

        self.pushButton_19.clicked.connect(self.Dark_Orange_Theme)
        self.pushButton_18.clicked.connect(self.Dark_Blue_Theme)
        self.pushButton_21.clicked.connect(self.Dark_Gray_Theme)
        self.pushButton_20.clicked.connect(self.QDark_Theme)

        self.pushButton_22.clicked.connect(self.Add_New_Client)
        self.pushButton_24.clicked.connect(self.Search_Client)
        self.pushButton_23.clicked.connect(self.Edit_Client)
        self.pushButton_25.clicked.connect(self.Delete_Client)

        self.pushButton_6.clicked.connect(self.Handel_Day_Operations)

        self.pushButton_29.clicked.connect(self.Export_Day_Operations)
        self.pushButton_27.clicked.connect(self.Export_Books)
        self.pushButton_28.clicked.connect(self.Export_Clients)

    def Show_Themes(self):
        self.groupBox_3.show()

    def Hiding_Themes(self):
        self.groupBox_3.hide()

    ######### opening tabs #################
    def Open_Day_To_Day_Tab(self): self.tabWidget.setCurrentIndex(0)
    def Open_Books_Tab(self): self.tabWidget.setCurrentIndex(1)
    def Open_CLients_Tab(self): self.tabWidget.setCurrentIndex(2)
    def Open_Users_Tab(self): self.tabWidget.setCurrentIndex(3)
    def Open_Settings_Tab(self): self.tabWidget.setCurrentIndex(4)

    ######### Day Operations #################
    def Handel_Day_Operations(self):
        book_title = self.lineEdit.text()
        client_name = self.lineEdit_29.text()
        type = self.comboBox.currentText()
        days_number = self.comboBox_2.currentIndex() + 1
        today_date = datetime.date.today()
        to_date = today_date + datetime.timedelta(days=days_number)

        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('''
                INSERT INTO dayoperations(book_name, client, type , days , date , `to`)
                VALUES (%s , %s , %s, %s , %s , %s)
            ''', (book_title, client_name, type, days_number, today_date, to_date))

            self.db.commit()
            self.statusBar().showMessage('New Operation Added')
            self.Show_All_Operations()
        except Exception as e:
            print(f"Day operations error: {e}")
            self.statusBar().showMessage('Error adding operation')

    def Show_All_Operations(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute(''' 
                SELECT book_name , client , type , date , `to` FROM dayoperations
            ''')
            data = self.cur.fetchall()

            self.tableWidget.setRowCount(0)
            self.tableWidget.insertRow(0)
            for row, form in enumerate(data):
                for column, item in enumerate(form):
                    self.tableWidget.setItem(row, column, QTableWidgetItem(str(item)))
                row_position = self.tableWidget.rowCount()
                self.tableWidget.insertRow(row_position)
        except Exception as e:
            print(f"Show operations error: {e}")

    ######### Books Operations #################
    def Add_New_Book(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            book_name = self.lineEdit_2.text()
            book_description = self.textEdit.toPlainText()
            book_code = self.lineEdit_3.text()
            book_category = self.comboBox_3.currentText()
            book_author = self.comboBox_4.currentText()
            book_publisher = self.comboBox_5.currentText()
            book_price = self.lineEdit_4.text()

            self.cur.execute('''
                INSERT INTO book(book_name, book_description, book_code, book_category, 
                book_author, book_publisher, book_price)
                VALUES (%s, %s, %s, %s, %s, %s, %s)
            ''', (book_name, book_description, book_code, book_category, book_author, book_publisher, book_price))

            self.db.commit()
            self.statusBar().showMessage('New Book Added')
            self.Show_All_Books()
        except Exception as e:
            print(f"Add book error: {e}")
            self.statusBar().showMessage('Error adding book')

    def Search_Books(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            search_term = self.lineEdit_5.text()
            
            self.cur.execute('''
                SELECT * FROM book WHERE book_name LIKE %s
            ''', ('%' + search_term + '%',))
            
            data = self.cur.fetchall()
            self.Display_Books_Data(data)
        except Exception as e:
            print(f"Search books error: {e}")

    def Edit_Books(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            book_id = self.lineEdit_6.text()
            book_name = self.lineEdit_2.text()
            book_description = self.textEdit.toPlainText()
            book_code = self.lineEdit_3.text()
            book_category = self.comboBox_3.currentText()
            book_author = self.comboBox_4.currentText()
            book_publisher = self.comboBox_5.currentText()
            book_price = self.lineEdit_4.text()

            self.cur.execute('''
                UPDATE book SET book_name=%s, book_description=%s, book_code=%s, 
                book_category=%s, book_author=%s, book_publisher=%s, book_price=%s
                WHERE id=%s
            ''', (book_name, book_description, book_code, book_category, book_author, book_publisher, book_price, book_id))

            self.db.commit()
            self.statusBar().showMessage('Book Updated')
            self.Show_All_Books()
        except Exception as e:
            print(f"Edit book error: {e}")
            self.statusBar().showMessage('Error updating book')

    def Delete_Books(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            book_id = self.lineEdit_6.text()
            
            warning = QMessageBox.warning(self, 'Delete Book', 
                                        f'Are you sure you want to delete book ID: {book_id}?',
                                        QMessageBox.Yes | QMessageBox.No)
            
            if warning == QMessageBox.Yes:
                self.cur.execute('DELETE FROM book WHERE id=%s', (book_id,))
                self.db.commit()
                self.statusBar().showMessage('Book Deleted')
                self.Show_All_Books()
        except Exception as e:
            print(f"Delete book error: {e}")
            self.statusBar().showMessage('Error deleting book')

    def Show_All_Books(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('SELECT * FROM book')
            data = self.cur.fetchall()
            self.Display_Books_Data(data)
        except Exception as e:
            print(f"Show books error: {e}")

    def Display_Books_Data(self, data):
        try:
            self.tableWidget_2.setRowCount(0)
            self.tableWidget_2.insertRow(0)
            for row, form in enumerate(data):
                for column, item in enumerate(form):
                    self.tableWidget_2.setItem(row, column, QTableWidgetItem(str(item)))
                row_position = self.tableWidget_2.rowCount()
                self.tableWidget_2.insertRow(row_position)
        except Exception as e:
            print(f"Display books error: {e}")

    ######### Settings Operations #################
    def Add_Category(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            category_name = self.lineEdit_7.text()
            
            self.cur.execute('INSERT INTO category(category_name) VALUES (%s)', (category_name,))
            self.db.commit()
            self.statusBar().showMessage('New Category Added')
            self.Show_Category()
            self.Show_Category_Combobox()
        except Exception as e:
            print(f"Add category error: {e}")

    def Add_Author(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            author_name = self.lineEdit_8.text()
            
            self.cur.execute('INSERT INTO authors(author_name) VALUES (%s)', (author_name,))
            self.db.commit()
            self.statusBar().showMessage('New Author Added')
            self.Show_Author()
            self.Show_Author_Combobox()
        except Exception as e:
            print(f"Add author error: {e}")

    def Add_Publisher(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            publisher_name = self.lineEdit_9.text()
            
            self.cur.execute('INSERT INTO publisher(publisher_name) VALUES (%s)', (publisher_name,))
            self.db.commit()
            self.statusBar().showMessage('New Publisher Added')
            self.Show_Publisher()
            self.Show_Publisher_Combobox()
        except Exception as e:
            print(f"Add publisher error: {e}")

    def Show_Category(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('SELECT category_name FROM category')
            data = self.cur.fetchall()
            
            self.listWidget.clear()
            for category in data:
                self.listWidget.addItem(category[0])
        except Exception as e:
            print(f"Show category error: {e}")

    def Show_Author(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('SELECT author_name FROM authors')
            data = self.cur.fetchall()
            
            self.listWidget_2.clear()
            for author in data:
                self.listWidget_2.addItem(author[0])
        except Exception as e:
            print(f"Show author error: {e}")

    def Show_Publisher(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('SELECT publisher_name FROM publisher')
            data = self.cur.fetchall()
            
            self.listWidget_3.clear()
            for publisher in data:
                self.listWidget_3.addItem(publisher[0])
        except Exception as e:
            print(f"Show publisher error: {e}")

    def Show_Category_Combobox(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('SELECT category_name FROM category')
            data = self.cur.fetchall()
            
            self.comboBox_3.clear()
            for category in data:
                self.comboBox_3.addItem(category[0])
        except Exception as e:
            print(f"Show category combobox error: {e}")

    def Show_Author_Combobox(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('SELECT author_name FROM authors')
            data = self.cur.fetchall()
            
            self.comboBox_4.clear()
            for author in data:
                self.comboBox_4.addItem(author[0])
        except Exception as e:
            print(f"Show author combobox error: {e}")

    def Show_Publisher_Combobox(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('SELECT publisher_name FROM publisher')
            data = self.cur.fetchall()
            
            self.comboBox_5.clear()
            for publisher in data:
                self.comboBox_5.addItem(publisher[0])
        except Exception as e:
            print(f"Show publisher combobox error: {e}")

    ######### Users Operations #################
    def Add_New_User(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            user_name = self.lineEdit_10.text()
            user_email = self.lineEdit_11.text()
            user_password = self.lineEdit_12.text()

            self.cur.execute('''
                INSERT INTO users(user_name, user_email, user_password)
                VALUES (%s, %s, %s)
            ''', (user_name, user_email, user_password))

            self.db.commit()
            self.statusBar().showMessage('New User Added')
        except Exception as e:
            print(f"Add user error: {e}")
            self.statusBar().showMessage('Error adding user')

    def Login(self):
        # Return to login window
        self.close()
        self.login_window = Login()
        self.login_window.show()

    def Edit_User(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            user_id = self.lineEdit_13.text()
            user_name = self.lineEdit_10.text()
            user_email = self.lineEdit_11.text()
            user_password = self.lineEdit_12.text()

            self.cur.execute('''
                UPDATE users SET user_name=%s, user_email=%s, user_password=%s
                WHERE idusers=%s
            ''', (user_name, user_email, user_password, user_id))

            self.db.commit()
            self.statusBar().showMessage('User Updated')
        except Exception as e:
            print(f"Edit user error: {e}")
            self.statusBar().showMessage('Error updating user')

    ######### Clients Operations #################
    def Add_New_Client(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            client_name = self.lineEdit_14.text()
            client_email = self.lineEdit_15.text()
            client_nationalid = self.lineEdit_16.text()

            self.cur.execute('''
                INSERT INTO clients(client_name, client_email, client_nationalid)
                VALUES (%s, %s, %s)
            ''', (client_name, client_email, client_nationalid))

            self.db.commit()
            self.statusBar().showMessage('New Client Added')
            self.Show_All_Clients()
        except Exception as e:
            print(f"Add client error: {e}")
            self.statusBar().showMessage('Error adding client')

    def Search_Client(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            search_term = self.lineEdit_17.text()
            
            self.cur.execute('''
                SELECT * FROM clients WHERE client_name LIKE %s
            ''', ('%' + search_term + '%',))
            
            data = self.cur.fetchall()
            self.Display_Clients_Data(data)
        except Exception as e:
            print(f"Search client error: {e}")

    def Edit_Client(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            client_id = self.lineEdit_18.text()
            client_name = self.lineEdit_14.text()
            client_email = self.lineEdit_15.text()
            client_nationalid = self.lineEdit_16.text()

            self.cur.execute('''
                UPDATE clients SET client_name=%s, client_email=%s, client_nationalid=%s
                WHERE idclients=%s
            ''', (client_name, client_email, client_nationalid, client_id))

            self.db.commit()
            self.statusBar().showMessage('Client Updated')
            self.Show_All_Clients()
        except Exception as e:
            print(f"Edit client error: {e}")
            self.statusBar().showMessage('Error updating client')

    def Delete_Client(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()
            
            client_id = self.lineEdit_18.text()
            
            warning = QMessageBox.warning(self, 'Delete Client', 
                                        f'Are you sure you want to delete client ID: {client_id}?',
                                        QMessageBox.Yes | QMessageBox.No)
            
            if warning == QMessageBox.Yes:
                self.cur.execute('DELETE FROM clients WHERE idclients=%s', (client_id,))
                self.db.commit()
                self.statusBar().showMessage('Client Deleted')
                self.Show_All_Clients()
        except Exception as e:
            print(f"Delete client error: {e}")
            self.statusBar().showMessage('Error deleting client')

    def Show_All_Clients(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('SELECT * FROM clients')
            data = self.cur.fetchall()
            self.Display_Clients_Data(data)
        except Exception as e:
            print(f"Show clients error: {e}")

    def Display_Clients_Data(self, data):
        try:
            self.tableWidget_3.setRowCount(0)
            self.tableWidget_3.insertRow(0)
            for row, form in enumerate(data):
                for column, item in enumerate(form):
                    self.tableWidget_3.setItem(row, column, QTableWidgetItem(str(item)))
                row_position = self.tableWidget_3.rowCount()
                self.tableWidget_3.insertRow(row_position)
        except Exception as e:
            print(f"Display clients error: {e}")

    ######### Export Operations #################
    def Export_Day_Operations(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('SELECT * FROM dayoperations')
            data = self.cur.fetchall()

            workbook = Workbook('day_operations.xlsx')
            worksheet = workbook.add_worksheet()

            worksheet.write('A1', 'ID')
            worksheet.write('B1', 'Book Name')
            worksheet.write('C1', 'Type')
            worksheet.write('D1', 'Days')
            worksheet.write('E1', 'Date')
            worksheet.write('F1', 'Client')
            worksheet.write('G1', 'To')

            row_number = 1
            for row in data:
                for column_number, data in enumerate(row):
                    worksheet.write(row_number, column_number, str(data))
                row_number += 1

            workbook.close()
            self.statusBar().showMessage('Day Operations Exported Successfully')
        except Exception as e:
            print(f"Export day operations error: {e}")
            self.statusBar().showMessage('Error exporting day operations')

    def Export_Books(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('SELECT * FROM book')
            data = self.cur.fetchall()

            workbook = Workbook('books.xlsx')
            worksheet = workbook.add_worksheet()

            headers = ['ID', 'Book Name', 'Description', 'Code', 'Category', 'Author', 'Publisher', 'Price']
            for col, header in enumerate(headers):
                worksheet.write(0, col, header)

            row_number = 1
            for row in data:
                for column_number, data in enumerate(row):
                    worksheet.write(row_number, column_number, str(data))
                row_number += 1

            workbook.close()
            self.statusBar().showMessage('Books Exported Successfully')
        except Exception as e:
            print(f"Export books error: {e}")
            self.statusBar().showMessage('Error exporting books')

    def Export_Clients(self):
        try:
            self.db = MySQLdb.connect(host='localhost', user='root', password='', db='library')
            self.cur = self.db.cursor()

            self.cur.execute('SELECT * FROM clients')
            data = self.cur.fetchall()

            workbook = Workbook('clients.xlsx')
            worksheet = workbook.add_worksheet()

            worksheet.write('A1', 'ID')
            worksheet.write('B1', 'Client Name')
            worksheet.write('C1', 'Email')
            worksheet.write('D1', 'National ID')

            row_number = 1
            for row in data:
                for column_number, data in enumerate(row):
                    worksheet.write(row_number, column_number, str(data))
                row_number += 1

            workbook.close()
            self.statusBar().showMessage('Clients Exported Successfully')
        except Exception as e:
            print(f"Export clients error: {e}")
            self.statusBar().showMessage('Error exporting clients')

    ######### Theme Operations #################
    def Dark_Blue_Theme(self):
        try:
            with open(os.path.join(BASE_DIR, "themes", "darkblue.css"), 'r') as f:
                self.setStyleSheet(f.read())
        except FileNotFoundError:
            print("Dark blue theme file not found")

    def Dark_Gray_Theme(self):
        try:
            with open(os.path.join(BASE_DIR, "themes", "darkgray.css"), 'r') as f:
                self.setStyleSheet(f.read())
        except FileNotFoundError:
            print("Dark gray theme file not found")

    def Dark_Orange_Theme(self):
        try:
            with open(os.path.join(BASE_DIR, "themes", "darkorange.css"), 'r') as f:
                self.setStyleSheet(f.read())
        except FileNotFoundError:
            print("Dark orange theme file not found")

    def QDark_Theme(self):
        try:
            with open(os.path.join(BASE_DIR, "themes", "qdark.css"), 'r') as f:
                self.setStyleSheet(f.read())
        except FileNotFoundError:
            print("QDark theme file not found")


def main():
    app = QApplication(sys.argv)
    window = Login()
    window.show()
    app.exec_()

if __name__ == '__main__':
    main()