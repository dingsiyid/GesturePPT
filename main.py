import os
import sys
import time
import re
import cv2
import numpy as np
from PyQt5.QtGui import QPixmap, QImage
from PyQt5.QtWidgets import QApplication, QMainWindow, QFileDialog, QMessageBox
from PyQt5.QtCore import QThread, pyqtSignal
from ui import Ui_MainWindow
from cvzone.HandTrackingModule import HandDetector

try:
    from pptx import Presentation
    from PIL import Image, ImageDraw, ImageFont
    PPTX_AVAILABLE = True
except ImportError:
    PPTX_AVAILABLE = False


class MainWindow(QMainWindow, Ui_MainWindow):
    _targettable_signal = pyqtSignal(str)
    def __init__(self):
        super().__init__()
        self.image_path = ""
        self.setupUi(self)
        self.setWindowTitle("智能手势控制系统")

        self.pushButton_detect.clicked.connect(self.detect)
        self.pushButton_stop.clicked.connect(self.stop)
        self.pushButton_upload.clicked.connect(self.upload_ppt)

        self.ppt_thread = PPT_Thread()
    
    def upload_ppt(self):
        if not PPTX_AVAILABLE:
            QMessageBox.critical(self, "错误", "请先安装 python-pptx 和 Pillow 库")
            return
        
        file_path, _ = QFileDialog.getOpenFileName(
            self, "选择PPT文件", "", 
            "PPT文件 (*.pptx);;所有文件 (*.*)"
        )
        if not file_path:
            return
        
        if not os.path.exists(file_path):
            QMessageBox.critical(self, "错误", "文件不存在！")
            return
        
        try:
            output_dir = 'static1'
            if not os.path.exists(output_dir):
                os.makedirs(output_dir)
            else:
                for f in os.listdir(output_dir):
                    file_path_full = os.path.join(output_dir, f)
                    if os.path.isfile(file_path_full):
                        os.remove(file_path_full)
            
            print("[日志] 开始转换PPT: " + file_path)
            
            # 优先使用COM转换
            success = self.convert_ppt_with_com(file_path, output_dir)
            
            if not success:
                print("[日志] COM转换失败，尝试python-pptx...")
                success = self.convert_ppt_with_pptx(file_path, output_dir)
            
            if not success:
                QMessageBox.critical(self, "错误", "PPT转换失败，请检查文件是否损坏")
            
        except Exception as e:
            QMessageBox.critical(self, "错误", f"处理PPT时发生错误: {str(e)}")
            print("[错误] " + str(e))
    
    def convert_ppt_with_com(self, file_path, output_dir):
        """使用COM转换PPT - 稳定版"""
        try:
            import win32com.client
            import pythoncom

            print("[日志] 尝试使用COM转换...")

            pythoncom.CoInitialize()

            abs_path = os.path.abspath(file_path)
            output_dir_abs = os.path.abspath(output_dir)

            # 确保输出目录存在
            if not os.path.exists(output_dir_abs):
                os.makedirs(output_dir_abs)

            app = None
            presentation = None

            try:
                # 创建PowerPoint应用程序
                app = win32com.client.Dispatch("PowerPoint.Application")
                # 必须设置为True，否则路径可能出错
                app.Visible = True

                print("[日志] PowerPoint已启动")

                # 打开演示文稿
                presentation = app.Presentations.Open(abs_path, WithWindow=True, ReadOnly=True)

                slide_count = presentation.Slides.Count
                print("[日志] PPT共 " + str(slide_count) + " 页")

                if slide_count == 0:
                    presentation.Close()
                    app.Quit()
                    return False

                # 导出每一页为图片
                for i in range(1, slide_count + 1):
                    slide = presentation.Slides(i)
                    output_path = os.path.join(output_dir_abs, str(i) + '.jpg')
                    output_path = os.path.abspath(output_path)
                    print("[日志] 导出第 " + str(i) + "/" + str(slide_count) + " 页: " + output_path)
                    slide.Export(output_path, "JPG", 1920, 1080)

                # 等待文件写入完成
                print("[日志] 等待文件写入完成...")
                time.sleep(2)

                # 检查生成的文件
                all_files = [f for f in os.listdir(output_dir_abs) if f.lower().endswith('.jpg')]
                print("[日志] 生成文件列表: " + str(all_files))

                if len(all_files) == 0:
                    print("[日志] 没有生成任何图片")
                    return False

                # 重新排序并重命名
                def extract_number(filename):
                    numbers = re.findall(r'\d+', filename)
                    if numbers:
                        return int(numbers[0])
                    return 0

                all_files.sort(key=extract_number)

                for idx, old_name in enumerate(all_files, 1):
                    old_path = os.path.join(output_dir_abs, old_name)
                    new_path = os.path.join(output_dir_abs, str(idx) + '.jpg')
                    if old_path != new_path and os.path.exists(old_path):
                        os.rename(old_path, new_path)
                        print("[日志] 重命名: " + old_name + " -> " + str(idx) + ".jpg")

                final_files = [f for f in os.listdir(output_dir_abs) if f.lower().endswith('.jpg')]
                final_count = len(final_files)
                print("[日志] 最终生成 " + str(final_count) + " 页图片")

                # 关闭PowerPoint
                try:
                    presentation.Close()
                except:
                    pass
                try:
                    app.Quit()
                except:
                    pass

                if final_count > 0:
                    QMessageBox.information(self, "成功", "PPT已成功切分为 " + str(final_count) + " 页")
                    return True
                else:
                    return False

            except Exception as e:
                print("[日志] PowerPoint COM错误: " + str(e))
                if presentation:
                    try:
                        presentation.Close()
                    except:
                        pass
                if app:
                    try:
                        app.Quit()
                    except:
                        pass
                return False

        except ImportError:
            print("[日志] pywin32未安装")
            return False
        except Exception as e:
            print("[日志] COM转换异常: " + str(e))
            return False
    
    def convert_ppt_with_pptx(self, file_path, output_dir):
        """使用python-pptx转换 - 备用方案"""
        try:
            print("[日志] 使用python-pptx转换...")
            
            abs_path = os.path.abspath(file_path)
            prs = Presentation(abs_path)
            slide_count = len(prs.slides)
            
            print("[日志] PPT共 " + str(slide_count) + " 页")
            
            if slide_count == 0:
                return False
            
            font = None
            font_paths = [
                "C:/Windows/Fonts/msyh.ttc",
                "C:/Windows/Fonts/simhei.ttf",
                "C:/Windows/Fonts/simsun.ttc",
            ]
            for fp in font_paths:
                try:
                    font = ImageFont.truetype(fp, 24)
                    print("[日志] 加载字体: " + fp)
                    break
                except:
                    continue
            if font is None:
                font = ImageFont.load_default()
            
            for i, slide in enumerate(prs.slides):
                img = Image.new('RGB', (1280, 720), color=(255, 255, 255))
                draw = ImageDraw.Draw(img)
                
                y_pos = 50
                text_found = False
                
                for shape in slide.shapes:
                    if hasattr(shape, "text") and shape.text and shape.text.strip():
                        text = shape.text.strip()
                        text_found = True
                        try:
                            left = shape.left / 914400 * 1280
                            top = shape.top / 914400 * 720
                            draw.text((left, top), text, fill=(0, 0, 0), font=font)
                        except:
                            draw.text((50, y_pos), text, fill=(0, 0, 0), font=font)
                            y_pos += 35
                            if y_pos > 680:
                                break
                
                if not text_found:
                    draw.text((500, 300), "第 " + str(i+1) + " 页", fill=(100, 100, 100), font=font)
                
                output_path = os.path.join(output_dir, str(i+1) + '.jpg')
                img.save(output_path, 'JPEG', quality=90)
                print("[日志] 第 " + str(i+1) + "/" + str(slide_count) + " 页完成")
            
            QMessageBox.information(self, "成功", "PPT已处理完成，共 " + str(slide_count) + " 页")
            return True
            
        except Exception as e:
            print("[日志] python-pptx转换失败: " + str(e))
            return False

    def detect(self):
        if self.radioButton_PPT.isChecked():
            self.ppt_thread.setinit(self.label_camera)
            self.ppt_thread.start()

    def stop(self):
        self.ppt_thread.setstop()
        self.label_camera.clear()


class PPT_Thread(QThread):
    finished = pyqtSignal(str)

    def __init__(self, parent=None):
        super(PPT_Thread, self).__init__(parent)

    def setinit(self, label):
        self.label_camera = label
        self.isstop = False

    def setstop(self):
        self.isstop = True

    def run(self):
        # 摄像头捕获
        cap = None
        for i in range(3):
            cap = cv2.VideoCapture(i, cv2.CAP_DSHOW)
            if cap.isOpened():
                print("[日志] 成功打开摄像头索引 " + str(i))
                break
            else:
                cap.release()
        
        if cap is None or not cap.isOpened():
            print("[日志] 无法打开摄像头")
            img = np.zeros((480, 640, 3), dtype=np.uint8)
            cv2.putText(img, "无法访问摄像头", (100, 240), cv2.FONT_HERSHEY_SIMPLEX, 1, (0, 0, 255), 2)
            self.display_image(img)
            return
        
        cap.set(cv2.CAP_PROP_FRAME_WIDTH, 640)
        cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 480)
        cap.set(cv2.CAP_PROP_FPS, 30)
        
        # 获取PPT图片
        folderpath = 'static1'
        pathImage = []
        try:
            all_files = os.listdir(folderpath)
            pathImage = sorted([f for f in all_files if f.lower().endswith('.jpg')], 
                              key=lambda x: int(re.findall(r'\d+', x)[0]) if re.findall(r'\d+', x) else 0)
            if not pathImage:
                print("[日志] static1文件夹为空")
        except Exception as e:
            print("[日志] 无法读取static1: " + str(e))
        
        if not pathImage:
            print("[日志] 没有PPT图片，等待上传")
            while self.isstop == False:
                success, img = cap.read()
                if not success:
                    continue
                img = cv2.flip(img, flipCode=1)
                cv2.putText(img, "请先上传PPT文件", (100, 240), cv2.FONT_HERSHEY_SIMPLEX, 1, (0, 0, 255), 2)
                self.display_image(img)
                cv2.waitKey(30)
                if self.isstop:
                    break
            cap.release()
            cv2.destroyAllWindows()
            return

        imgNumber = 0
        alpha = 0.8
        ws, hs = int(480*alpha), int(270*alpha)
        threshold = 250
        
        buttonPressed = False
        buttonCounter = 0
        buttonDelay = 30
        
        annotations = [[]]
        annotationNumber = -1
        annotationStart = False
        
        detector = HandDetector(maxHands=1, detectionCon=0.8)
        
        face_detector = cv2.CascadeClassifier(
            cv2.data.haarcascades + 'haarcascade_frontalface_default.xml'
        )
        
        teacher_encoding = None
        teacher_locked = False
        teacher_active = False
        
        print("[日志] 手势识别已启动")
        print("[日志] 共加载 " + str(len(pathImage)) + " 页PPT")
        
        frame_count = 0
        hand_detect_skip = 3
        face_detect_skip = 5
        
        while self.isstop == False:
            success, img = cap.read()
            if not success:
                continue
            
            frame_count += 1
            
            if imgNumber >= len(pathImage):
                imgNumber = len(pathImage) - 1
            if imgNumber < 0:
                imgNumber = 0
            
            pathFullImage = os.path.join(folderpath, pathImage[imgNumber])
            imgCurrent = cv2.imread(pathFullImage)
            
            if imgCurrent is None:
                imgCurrent = np.ones((720, 1280, 3), dtype=np.uint8) * 255
                cv2.putText(imgCurrent, "无法加载: " + pathImage[imgNumber], 
                           (100, 360), cv2.FONT_HERSHEY_SIMPLEX, 1, (0, 0, 255), 2)
            
            img = cv2.flip(img, flipCode=1)
            
            # 人脸检测
            is_teacher_present = False
            if frame_count % face_detect_skip == 0:
                gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                faces = face_detector.detectMultiScale(gray, 1.1, 5, minSize=(50, 50))
                
                for (x, y, w, h) in faces:
                    cv2.rectangle(img, (x, y), (x+w, y+h), (255, 0, 0), 2)
                
                if not teacher_locked:
                    if len(faces) > 0:
                        (x, y, w, h) = max(faces, key=lambda f: f[2] * f[3])
                        face_roi = gray[y:y+h, x:x+w]
                        if face_roi.size > 0:
                            face_roi = cv2.resize(face_roi, (64, 64))
                            teacher_encoding = face_roi.flatten().copy()
                            teacher_locked = True
                            teacher_active = True
                            print("[日志] 教师已锁定")
                else:
                    if len(faces) > 0:
                        (x, y, w, h) = max(faces, key=lambda f: f[2] * f[3])
                        face_roi = gray[y:y+h, x:x+w]
                        if face_roi.size > 0:
                            face_roi = cv2.resize(face_roi, (64, 64))
                            current_encoding = face_roi.flatten()
                            diff = np.sum((teacher_encoding - current_encoding) ** 2)
                            diff = diff / (64 * 64)
                            if diff < 250:
                                is_teacher_present = True
                                teacher_active = True
                            else:
                                teacher_active = False
                    else:
                        teacher_active = False
            
            # 显示状态
            if teacher_locked:
                if teacher_active:
                    cv2.putText(img, "Teacher Locked", (10, 30), cv2.FONT_HERSHEY_SIMPLEX, 0.7, (0, 255, 0), 2)
                else:
                    cv2.putText(img, "Waiting Teacher...", (10, 30), cv2.FONT_HERSHEY_SIMPLEX, 0.7, (0, 0, 255), 2)
            else:
                cv2.putText(img, "Face Camera to Lock", (10, 30), cv2.FONT_HERSHEY_SIMPLEX, 0.7, (0, 0, 255), 2)
            
            # 手部检测
            hands = None
            if teacher_locked and teacher_active and frame_count % hand_detect_skip == 0:
                hands, img = detector.findHands(img, draw=False)
                if hands:
                    for hand in hands:
                        lmList = hand['lmList']
                        for lm in lmList:
                            cx, cy = int(lm[0]), int(lm[1])
                            cv2.circle(img, (cx, cy), 4, (0, 255, 0), cv2.FILLED)
                        connections = [
                            (0, 1), (1, 2), (2, 3), (3, 4),
                            (0, 5), (5, 6), (6, 7), (7, 8),
                            (0, 9), (9, 10), (10, 11), (11, 12),
                            (0, 13), (13, 14), (14, 15), (15, 16),
                            (0, 17), (17, 18), (18, 19), (19, 20),
                            (5, 9), (9, 13), (13, 17)
                        ]
                        for i, j in connections:
                            if i < len(lmList) and j < len(lmList):
                                x1, y1 = int(lmList[i][0]), int(lmList[i][1])
                                x2, y2 = int(lmList[j][0]), int(lmList[j][1])
                                cv2.line(img, (x1, y1), (x2, y2), (0, 255, 0), 2)
            
            cv2.line(img, (0, threshold), (640, threshold), (0, 255, 0), 2)
            cv2.rectangle(img, (150, 0), (550, 280), (255, 0, 0), 2)
            
            lock_text = "LOCKED" if teacher_locked and teacher_active else "WAITING"
            color = (0, 255, 0) if teacher_locked and teacher_active else (0, 0, 255)
            cv2.putText(img, lock_text, (560, 30), cv2.FONT_HERSHEY_SIMPLEX, 0.6, color, 2)
            
            # 手势控制
            if teacher_locked and teacher_active and hands and buttonPressed is False:
                hand = hands[0]
                fingers = detector.fingersUp(hand)
                
                lmList = hand['lmList']
                xval = int(np.interp(lmList[8][0], [150, 640], [0, 1280]))
                yval = int(np.interp(lmList[8][1], [0, 280], [0, 720]))
                cx, cy = hand['center']
                
                if cy < threshold:
                    if fingers == [1, 0, 0, 0, 0]:
                        if imgNumber > 0:
                            buttonPressed = True
                            imgNumber -= 1
                            print("[日志] 上一页")
                    
                    if fingers == [0, 0, 0, 0, 1]:
                        if imgNumber < len(pathImage) - 1:
                            buttonPressed = True
                            imgNumber += 1
                            print("[日志] 下一页")
                
                if fingers == [0, 1, 0, 0, 0]:
                    if annotationStart == False:
                        annotationStart = True
                        annotationNumber += 1
                        annotations.append([])
                    cv2.circle(imgCurrent, (xval, yval), 8, (0, 255, 255), -1)
                    annotations[annotationNumber].append((xval, yval))
                else:
                    annotationStart = False
                
                if fingers == [0, 1, 1, 0, 0]:
                    cv2.circle(imgCurrent, (xval, yval), 15, (0, 255, 255), -1)
                    cv2.circle(imgCurrent, (xval, yval), 16, (0, 0, 255), 3)
                
                if fingers == [0, 1, 1, 1, 0]:
                    if annotations:
                        annotations.pop(-1)
                        annotationNumber -= 1
                        annotationStart = False
                        print("[日志] 撤销板书")
            
            if buttonPressed:
                buttonCounter += 1
                if buttonCounter > buttonDelay:
                    buttonPressed = False
                    buttonCounter = 0
            
            for i in range(len(annotations)):
                for j in range(len(annotations[i])):
                    if j != 0:
                        cv2.line(imgCurrent, annotations[i][j-1], annotations[i][j], (0, 0, 255), 5)
            
            cv2.putText(imgCurrent, "Page " + str(imgNumber + 1) + "/" + str(len(pathImage)), 
                       (10, 30), cv2.FONT_HERSHEY_SIMPLEX, 0.8, (0, 0, 255), 2)
            
            imgSmall = cv2.resize(img, (ws, hs))
            h, w, _ = imgCurrent.shape
            imgCurrent[h-hs:h, w-ws:w] = imgSmall
            
            cv2.namedWindow('PPT Control', cv2.WINDOW_NORMAL)
            cv2.imshow('PPT Control', imgCurrent)
            
            if frame_count % 2 == 0:
                self.display_image(img)
            
            k = cv2.waitKey(1)
            if k & 0xFF == 27:
                break
        
        cap.release()
        cv2.destroyAllWindows()

    def display_image(self, img):
        try:
            if img is None:
                return
            height, width, channel = img.shape
            bytes_per_line = 3 * width
            q_image = QImage(img.data, width, height, bytes_per_line, QImage.Format_RGB888).rgbSwapped()
            pixmap = QPixmap.fromImage(q_image)
            if self.label_camera.width() > 0 and self.label_camera.height() > 0:
                pixmap = pixmap.scaled(
                    self.label_camera.width(), 
                    self.label_camera.height(),
                    aspectRatioMode=1
                )
            self.label_camera.setPixmap(pixmap)
            self.label_camera.repaint()
        except Exception as e:
            print("显示错误: " + str(e))


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())