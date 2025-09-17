import sqlite3
import os
from datetime import datetime

class DatabaseManager:
    def __init__(self, db_path="geometal.db"):
        self.db_path = db_path
        self.init_database()
    
    def get_connection(self):
        """Получить соединение с базой данных"""
        return sqlite3.connect(self.db_path)
    
    def init_database(self):
        """Инициализация базы данных и создание таблиц"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Создание таблицы Организации
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS organizations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                description TEXT,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        ''')
        
        # Создание таблицы Объекты
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS objects (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                organization_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                address TEXT,
                description TEXT,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (organization_id) REFERENCES organizations (id)
            )
        ''')
        
        # Создание таблицы Площадки
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS sites (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                object_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                material TEXT,
                work_date DATE,
                joints_count INTEGER,
                conclusion TEXT,
                conclusion_date DATE,
                invoice_number TEXT,
                invoice_date DATE,
                folder TEXT,
                contract TEXT,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (object_id) REFERENCES objects (id)
            )
        ''')
        
        # Создание таблицы Данные площадки
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS site_data (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                conclusion TEXT,
                conclusion_date DATE,
                application TEXT,
                application_date DATE,
                work_date DATE,
                material TEXT,
                pipe_joint TEXT,
                joints_count INTEGER,
                linear_meters REAL,
                weld_number TEXT,
                connection_type TEXT,
                detected_defects TEXT,
                volume_assessment TEXT,
                welder1 TEXT,
                welder2 TEXT,
                welder3 TEXT,
                attachment TEXT,
                device TEXT,
                work_type TEXT,
                invoice_number TEXT,
                invoice_date DATE,
                folder TEXT,
                contract TEXT,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (site_id) REFERENCES sites (id)
            )
        ''')
        
        conn.commit()
        conn.close()
    
    def update_site_aggregation(self, site_id):
        """Обновить агрегированные данные площадки на основе детальных данных"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Получаем все данные площадки
        cursor.execute("SELECT * FROM site_data WHERE site_id = ?", (site_id,))
        site_data_records = cursor.fetchall()
        
        if not site_data_records:
            # Если нет данных, оставляем площадку как есть
            conn.close()
            return
        
        # Агрегируем данные
        total_joints = sum(record[10] for record in site_data_records if record[10])  # joints_count
        total_linear_meters = sum(record[11] for record in site_data_records if record[11])  # linear_meters
        
        # Определяем общее заключение
        conclusions = [record[3] for record in site_data_records if record[3]]  # conclusion
        if "Брак" in conclusions:
            overall_conclusion = "Брак"
        elif "Годно" in conclusions:
            overall_conclusion = "Годно"
        else:
            overall_conclusion = conclusions[0] if conclusions else ""
        
        # Берем материал из первого записи (предполагаем, что все записи одной площадки имеют одинаковый материал)
        material = site_data_records[0][7] if site_data_records[0][7] else ""  # material
        
        # Берем даты из первой записи
        work_date = site_data_records[0][6] if site_data_records[0][6] else ""  # work_date
        conclusion_date = site_data_records[0][4] if site_data_records[0][4] else ""  # conclusion_date
        
        # Обновляем площадку
        cursor.execute("""
            UPDATE sites 
            SET joints_count = ?, 
                conclusion = ?, 
                conclusion_date = ?,
                material = ?,
                work_date = ?
            WHERE id = ?
        """, (total_joints, overall_conclusion, conclusion_date, material, work_date, site_id))
        
        conn.commit()
        conn.close()
    
    def get_sites_with_aggregated_data(self, object_id=None):
        """Получить площадки с агрегированными данными"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        if object_id:
            cursor.execute("""
                SELECT s.id, s.object_id, s.name, 
                       COALESCE(GROUP_CONCAT(DISTINCT sd.work_date), '') as work_date,
                       COUNT(sd.id) as joints_count, s.conclusion, s.conclusion_date, 
                       s.invoice_number, s.invoice_date, s.folder, s.contract,
                       COALESCE(SUM(sd.linear_meters), 0) as total_linear_meters,
                       COALESCE(GROUP_CONCAT(DISTINCT sd.work_type), '') as work_types,
                       COALESCE(GROUP_CONCAT(DISTINCT sd.material), '') as material
                FROM sites s
                LEFT JOIN site_data sd ON s.id = sd.site_id
                WHERE s.object_id = ?
                GROUP BY s.id, s.object_id, s.name, 
                         s.conclusion, s.conclusion_date, 
                         s.invoice_number, s.invoice_date, s.folder, s.contract
                ORDER BY s.name
            """, (object_id,))
        else:
            cursor.execute("""
                SELECT s.id, s.object_id, s.name, 
                       COALESCE(GROUP_CONCAT(DISTINCT sd.work_date), '') as work_date,
                       COUNT(sd.id) as joints_count, s.conclusion, s.conclusion_date, 
                       s.invoice_number, s.invoice_date, s.folder, s.contract,
                       COALESCE(SUM(sd.linear_meters), 0) as total_linear_meters,
                       COALESCE(GROUP_CONCAT(DISTINCT sd.work_type), '') as work_types,
                       COALESCE(GROUP_CONCAT(DISTINCT sd.material), '') as material
                FROM sites s
                LEFT JOIN site_data sd ON s.id = sd.site_id
                GROUP BY s.id, s.object_id, s.name, 
                         s.conclusion, s.conclusion_date, 
                         s.invoice_number, s.invoice_date, s.folder, s.contract
                ORDER BY s.name
            """)
        
        result = cursor.fetchall()
        conn.close()
        return result
    
    def get_organizations(self):
        """Получить список организаций"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute("SELECT id, name, description FROM organizations ORDER BY name")
        result = cursor.fetchall()
        conn.close()
        return result
    
    def get_objects(self, organization_id=None):
        """Получить список объектов"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        if organization_id:
            cursor.execute("""
                SELECT o.id, o.name, o.address, 
                       (SELECT COUNT(*) FROM sites s WHERE s.object_id = o.id) as sites_count
                FROM objects o 
                WHERE o.organization_id = ? 
                ORDER BY o.name
            """, (organization_id,))
        else:
            cursor.execute("""
                SELECT o.id, o.name, o.address, 
                       (SELECT COUNT(*) FROM sites s WHERE s.object_id = o.id) as sites_count
                FROM objects o 
                ORDER BY o.name
            """)
        
        result = cursor.fetchall()
        conn.close()
        return result
    
    def get_sites(self, object_id=None):
        """Получить список площадок"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        if object_id:
            cursor.execute("""
                SELECT id, name, material, work_date, joints_count, conclusion, 
                       conclusion_date, invoice_number, invoice_date, folder, contract
                FROM sites 
                WHERE object_id = ? 
                ORDER BY name
            """, (object_id,))
        else:
            cursor.execute("""
                SELECT id, name, material, work_date, joints_count, conclusion, 
                       conclusion_date, invoice_number, invoice_date, folder, contract
                FROM sites 
                ORDER BY name
            """)
        
        result = cursor.fetchall()
        conn.close()
        return result
    
    def get_site_data(self, site_id=None):
        """Получить данные площадки"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        if site_id:
            cursor.execute("""
                SELECT id, name, conclusion, conclusion_date, application, application_date, 
                       work_date, material, pipe_joint, joints_count, linear_meters, weld_number, 
                       connection_type, detected_defects, volume_assessment, welder1, welder2, welder3, 
                       attachment, device, work_type, invoice_number, invoice_date, folder, contract
                FROM site_data 
                WHERE site_id = ? 
                ORDER BY name
            """, (site_id,))
        else:
            cursor.execute("""
                SELECT id, name, conclusion, conclusion_date, application, application_date, 
                       work_date, material, pipe_joint, joints_count, linear_meters, weld_number, 
                       connection_type, detected_defects, volume_assessment, welder1, welder2, welder3, 
                       attachment, device, work_type, invoice_number, invoice_date, folder, contract
                FROM site_data 
                ORDER BY name
            """)
        
        result = cursor.fetchall()
        conn.close()
        return result
    
    # Методы для добавления записей
    def add_organization(self, name, description=""):
        """Добавить организацию"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute(
            "INSERT INTO organizations (name, description) VALUES (?, ?)",
            (name, description)
        )
        conn.commit()
        org_id = cursor.lastrowid
        conn.close()
        return org_id
    
    def add_object(self, organization_id, name, address="", description=""):
        """Добавить объект"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute(
            "INSERT INTO objects (organization_id, name, address, description) VALUES (?, ?, ?, ?)",
            (organization_id, name, address, description)
        )
        conn.commit()
        obj_id = cursor.lastrowid
        conn.close()
        return obj_id
    
    def add_site(self, object_id, name, material="", work_date=None, joints_count=None, 
                 conclusion="", conclusion_date=None, invoice_number="", invoice_date=None, 
                 folder="", contract=""):
        """Добавить площадку"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute(
            """INSERT INTO sites (object_id, name, material, work_date, joints_count, 
               conclusion, conclusion_date, invoice_number, invoice_date, folder, contract) 
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (object_id, name, material, work_date, joints_count, conclusion, 
             conclusion_date, invoice_number, invoice_date, folder, contract)
        )
        conn.commit()
        site_id = cursor.lastrowid
        conn.close()
        return site_id
    
    def update_site(self, site_id, name, material, work_date, joints_count, conclusion, conclusion_date, invoice_number, invoice_date, folder, contract):
        """Обновить площадку"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE sites 
            SET name = ?, material = ?, work_date = ?, joints_count = ?, 
                conclusion = ?, conclusion_date = ?, invoice_number = ?, 
                invoice_date = ?, folder = ?, contract = ?
            WHERE id = ?
        """, (name, material, work_date, joints_count, conclusion, conclusion_date, 
              invoice_number, invoice_date, folder, contract, site_id))
        conn.commit()
        conn.close()
        print(f"Обновлена площадка: {name} (ID: {site_id})")
        return site_id
    
    def add_site_data(self, site_id, name, conclusion="", conclusion_date=None, 
                      application="", application_date=None, work_date=None, material="", 
                      pipe_joint="", joints_count=None, linear_meters=None, weld_number="", 
                      connection_type="", detected_defects="", volume_assessment="", 
                      welder1="", welder2="", welder3="", attachment="", device="", 
                      work_type="", invoice_number="", invoice_date=None, folder="", contract=""):
        """Добавить данные площадки"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute(
            """INSERT INTO site_data (site_id, name, conclusion, conclusion_date, application, 
               application_date, work_date, material, pipe_joint, joints_count, linear_meters, 
               weld_number, connection_type, detected_defects, volume_assessment, welder1, 
               welder2, welder3, attachment, device, work_type, invoice_number, invoice_date, 
               folder, contract) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (site_id, name, conclusion, conclusion_date, application, application_date, 
             work_date, material, pipe_joint, joints_count, linear_meters, weld_number, 
             connection_type, detected_defects, volume_assessment, welder1, welder2, welder3, 
             attachment, device, work_type, invoice_number, invoice_date, folder, contract)
        )
        conn.commit()
        data_id = cursor.lastrowid
        conn.close()
        
        # Обновляем агрегированные данные площадки
        self.update_site_aggregation(site_id)
        
        return data_id
    
    # Методы для удаления записей
    def delete_organization(self, org_id):
        """Удалить организацию и все связанные данные"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Получаем все объекты организации
        cursor.execute("SELECT id FROM objects WHERE organization_id = ?", (org_id,))
        objects = cursor.fetchall()
        
        # Для каждого объекта удаляем все площадки и их данные
        for (obj_id,) in objects:
            # Получаем все площадки объекта
            cursor.execute("SELECT id FROM sites WHERE object_id = ?", (obj_id,))
            sites = cursor.fetchall()
            
            # Для каждой площадки удаляем все данные
            for (site_id,) in sites:
                cursor.execute("DELETE FROM site_data WHERE site_id = ?", (site_id,))
            
            # Удаляем все площадки объекта
            cursor.execute("DELETE FROM sites WHERE object_id = ?", (obj_id,))
        
        # Удаляем все объекты организации
        cursor.execute("DELETE FROM objects WHERE organization_id = ?", (org_id,))
        
        # Удаляем саму организацию
        cursor.execute("DELETE FROM organizations WHERE id = ?", (org_id,))
        
        conn.commit()
        conn.close()
    
    def delete_object(self, obj_id):
        """Удалить объект и все связанные данные"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Получаем все площадки объекта
        cursor.execute("SELECT id FROM sites WHERE object_id = ?", (obj_id,))
        sites = cursor.fetchall()
        
        # Для каждой площадки удаляем все данные
        for (site_id,) in sites:
            cursor.execute("DELETE FROM site_data WHERE site_id = ?", (site_id,))
        
        # Удаляем все площадки объекта
        cursor.execute("DELETE FROM sites WHERE object_id = ?", (obj_id,))
        
        # Удаляем сам объект
        cursor.execute("DELETE FROM objects WHERE id = ?", (obj_id,))
        
        conn.commit()
        conn.close()
    
    def delete_site(self, site_id):
        """Удалить площадку и все связанные данные"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Удаляем все данные площадки
        cursor.execute("DELETE FROM site_data WHERE site_id = ?", (site_id,))
        
        # Удаляем саму площадку
        cursor.execute("DELETE FROM sites WHERE id = ?", (site_id,))
        
        conn.commit()
        conn.close()
    
    def delete_site_data(self, data_id):
        """Удалить данные площадки"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Получаем site_id перед удалением
        cursor.execute("SELECT site_id FROM site_data WHERE id = ?", (data_id,))
        result = cursor.fetchone()
        if result:
            site_id = result[0]
        else:
            conn.close()
            return
        
        cursor.execute("DELETE FROM site_data WHERE id = ?", (data_id,))
        conn.commit()
        conn.close()
        
        # Обновляем агрегированные данные площадки
        self.update_site_aggregation(site_id)
    
    def update_sites_invoice_number(self, site_ids, invoice_number, invoice_date=None):
        """Обновить номер счета и дату счета для нескольких площадок"""
        if not site_ids:
            return
        
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Создаем плейсхолдеры для IN запроса
        placeholders = ','.join(['?' for _ in site_ids])
        
        if invoice_date:
            cursor.execute(f"""
                UPDATE sites 
                SET invoice_number = ?, invoice_date = ?
                WHERE id IN ({placeholders})
            """, [invoice_number, invoice_date] + list(site_ids))
        else:
            cursor.execute(f"""
                UPDATE sites 
                SET invoice_number = ?
                WHERE id IN ({placeholders})
            """, [invoice_number] + list(site_ids))
        
        conn.commit()
        conn.close()
        
        date_info = f" и дата '{invoice_date}'" if invoice_date else ""
        print(f"Обновлен номер счета '{invoice_number}'{date_info} для {len(site_ids)} площадок")

    def update_site_data_field(self, data_id, field_name, new_value):
        """Обновить конкретное поле в данных площадки"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Проверяем, что поле существует
        valid_fields = [
            'name', 'conclusion', 'conclusion_date', 'application', 'application_date',
            'work_date', 'material', 'pipe_joint', 'joints_count', 'linear_meters',
            'weld_number', 'connection_type', 'detected_defects', 'volume_assessment',
            'welder1', 'welder2', 'welder3', 'attachment', 'device', 'work_type',
            'invoice_number', 'invoice_date', 'folder', 'contract'
        ]
        
        if field_name not in valid_fields:
            raise ValueError(f"Неизвестное поле: {field_name}")
        
        # Обновляем поле
        query = f"UPDATE site_data SET {field_name} = ? WHERE id = ?"
        cursor.execute(query, (new_value, data_id))
        
        conn.commit()
        conn.close()
        
        # Получаем site_id для обновления агрегации
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute("SELECT site_id FROM site_data WHERE id = ?", (data_id,))
        result = cursor.fetchone()
        conn.close()
        
        if result:
            site_id = result[0]
            # Обновляем агрегированные данные площадки
            self.update_site_aggregation(site_id)
    
    def get_organization_by_object_id(self, object_id):
        """Получить данные организации по ID объекта"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute('''
            SELECT o.id, o.name, o.address, o.description, 
                   org.id, org.name, org.description
            FROM objects o
            JOIN organizations org ON o.organization_id = org.id
            WHERE o.id = ?
        ''', (object_id,))
        
        result = cursor.fetchone()
        conn.close()
        
        if result:
            return {
                'object_id': result[0],
                'object_name': result[1],
                'object_address': result[2],
                'object_description': result[3],
                'organization_id': result[4],
                'organization_name': result[5],
                'organization_description': result[6]
            }
        return None
    
    def get_previous_site_data(self, object_id):
        """Получить данные из предыдущих площадок объекта для автозаполнения"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Получаем уникальные значения из предыдущих площадок и их данных
        cursor.execute('''
            SELECT DISTINCT 
                sd.name,
                s.conclusion,
                sd.conclusion_date,
                sd.application,
                sd.application_date,
                sd.work_date,
                sd.material,
                sd.pipe_joint,
                sd.linear_meters,
                sd.joints_count,
                sd.weld_number,
                sd.connection_type,
                sd.detected_defects,
                sd.volume_assessment,
                sd.welder1,
                sd.welder2,
                sd.welder3,
                sd.attachment,
                sd.device,
                sd.work_type,
                s.invoice_number,
                sd.invoice_date,
                s.folder,
                s.contract
            FROM sites s
            LEFT JOIN site_data sd ON s.id = sd.site_id
            WHERE s.object_id = ?
            AND (sd.material IS NOT NULL AND sd.material != '' 
                 OR sd.application IS NOT NULL AND sd.application != ''
                 OR sd.connection_type IS NOT NULL AND sd.connection_type != ''
                 OR sd.detected_defects IS NOT NULL AND sd.detected_defects != ''
                 OR sd.volume_assessment IS NOT NULL AND sd.volume_assessment != ''
                 OR sd.welder1 IS NOT NULL AND sd.welder1 != ''
                 OR sd.welder2 IS NOT NULL AND sd.welder2 != ''
                 OR sd.welder3 IS NOT NULL AND sd.welder3 != ''
                 OR sd.attachment IS NOT NULL AND sd.attachment != ''
                 OR sd.device IS NOT NULL AND sd.device != ''
                 OR sd.work_type IS NOT NULL AND sd.work_type != '')
        ''', (object_id,))
        
        results = cursor.fetchall()
        conn.close()
        
        # Группируем данные по полям
        data = {
            'names': set(),
            'conclusions': set(),
            'conclusion_dates': set(),
            'applications': set(),
            'application_dates': set(),
            'work_dates': set(),
            'materials': set(),
            'pipe_joints': set(),
            'linear_meters': set(),
            'joints_counts': set(),
            'weld_numbers': set(),
            'connection_types': set(),
            'detected_defects': set(),
            'volume_assessments': set(),
            'welders1': set(),
            'welders2': set(),
            'welders3': set(),
            'attachments': set(),
            'devices': set(),
            'work_types': set(),
            'invoice_numbers': set(),
            'invoice_dates': set(),
            'folders': set(),
            'contracts': set()
        }
        
        for row in results:
            # Обрабатываем поля в том же порядке, что и в SELECT
            # sd.name, s.conclusion, sd.conclusion_date, sd.application, sd.application_date,
            # sd.work_date, s.material, sd.pipe_joint, sd.linear_meters, sd.joints_count,
            # sd.weld_number, sd.connection_type, sd.detected_defects, sd.volume_assessment,
            # sd.welder1, sd.welder2, sd.welder3, sd.attachment, sd.device, sd.work_type,
            # s.invoice_number, sd.invoice_date, s.folder, s.contract
            if row[0]: data['names'].add(row[0])            # sd.name
            if row[1]: data['conclusions'].add(row[1])      # s.conclusion
            if row[2]: data['conclusion_dates'].add(row[2]) # sd.conclusion_date
            if row[3]: data['applications'].add(row[3])     # sd.application
            if row[4]: data['application_dates'].add(row[4]) # sd.application_date
            if row[5]: data['work_dates'].add(row[5])       # sd.work_date
            if row[6]: data['materials'].add(row[6])        # s.material
            if row[7]: data['pipe_joints'].add(row[7])      # sd.pipe_joint
            if row[8]: data['linear_meters'].add(row[8])    # sd.linear_meters
            if row[9]: data['joints_counts'].add(row[9])    # sd.joints_count
            if row[10]: data['weld_numbers'].add(row[10])   # sd.weld_number
            if row[11]: data['connection_types'].add(row[11]) # sd.connection_type
            if row[12]: data['detected_defects'].add(row[12]) # sd.detected_defects
            if row[13]: data['volume_assessments'].add(row[13]) # sd.volume_assessment
            if row[14]: data['welders1'].add(row[14])       # sd.welder1
            if row[15]: data['welders2'].add(row[15])       # sd.welder2
            if row[16]: data['welders3'].add(row[16])       # sd.welder3
            if row[17]: data['attachments'].add(row[17])    # sd.attachment
            if row[18]: data['devices'].add(row[18])        # sd.device
            if row[19]: data['work_types'].add(row[19])     # sd.work_type
            if row[20]: data['invoice_numbers'].add(row[20]) # s.invoice_number
            if row[21]: data['invoice_dates'].add(row[21])  # sd.invoice_date
            if row[22]: data['folders'].add(row[22])        # s.folder
            if row[23]: data['contracts'].add(row[23])      # s.contract
        
        # Преобразуем множества в отсортированные списки
        for key in data:
            data[key] = sorted(list(data[key]))
        
        return data
    
    def get_site_by_id(self, site_id):
        """Получить площадку по ID"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute("""
            SELECT id, object_id, name, material, work_date, joints_count, 
                   conclusion, conclusion_date, invoice_number, invoice_date, folder, contract
            FROM sites 
            WHERE id = ?
        """, (site_id,))
        result = cursor.fetchone()
        conn.close()
        return result
    
    def get_organization_by_id(self, org_id):
        """Получить организацию по ID"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute("""
            SELECT id, name, description
            FROM organizations 
            WHERE id = ?
        """, (org_id,))
        result = cursor.fetchone()
        conn.close()
        return result
    
    def get_object_by_id(self, obj_id):
        """Получить объект по ID"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute("""
            SELECT id, organization_id, name, address, description
            FROM objects 
            WHERE id = ?
        """, (obj_id,))
        result = cursor.fetchone()
        conn.close()
        return result
    
    def get_site_data_for_word_export(self, site_id):
        """Получить данные площадки для экспорта в Word шаблон"""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Получаем данные площадки с информацией об организации и объекте
        cursor.execute("""
            SELECT 
                s.id, s.name, s.work_date, s.joints_count, 
                s.conclusion, s.conclusion_date, s.invoice_number, s.invoice_date, 
                s.folder, s.contract,
                o.name as object_name, o.address as object_address,
                org.name as organization_name, org.description as organization_description
            FROM sites s
            JOIN objects o ON s.object_id = o.id
            JOIN organizations org ON o.organization_id = org.id
            WHERE s.id = ?
        """, (site_id,))
        
        site_info = cursor.fetchone()
        if not site_info:
            conn.close()
            return None
        
        # Получаем детальные данные площадки (швы)
        cursor.execute("""
            SELECT weld_number, connection_type, detected_defects, volume_assessment,
                   welder1, welder2, welder3, application, application_date, material, attachment
            FROM site_data 
            WHERE site_id = ? 
            ORDER BY weld_number
        """, (site_id,))
        
        welds_data = cursor.fetchall()
        
        # Получаем материал из первого шва, если есть данные
        material = ''
        if welds_data and len(welds_data) > 0:
            first_weld = welds_data[0]
            if len(first_weld) >= 11:  # Проверяем, что у нас достаточно данных
                material = first_weld[9] or ''  # material находится в индексе 9
        
        # Добавляем материал в site_info
        site_info_list = list(site_info)
        site_info_list.insert(2, material)  # Вставляем материал в позицию 2
        
        conn.close()
        
        return {
            'site_info': tuple(site_info_list),
            'welds_data': welds_data
        }