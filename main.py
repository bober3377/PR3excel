import uuid
from fastapi import FastAPI, Body, status, HTTPException
from fastapi.responses import JSONResponse, FileResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from typing import List, Optional
import asyncpg
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
import tempfile
import datetime


# Модели данных
class GroupBase(BaseModel):
    Kurs: str
    col_studentov: int
    Fio_prepoda: str
    dIscipline: str
    casi: int  # Это будет связано с таблицей casi


class GroupCreate(GroupBase):
    pass


class Group(GroupBase):
    ID_gruppa: int

    class Config:
        from_attributes = True


# Настройки базы данных
DATABASE_URL = "postgresql://postgres:1234@localhost/dekanat"


async def get_db_connection():
    return await asyncpg.connect(DATABASE_URL)


app = FastAPI()

# CORS middleware
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.on_event("startup")
async def startup():
    app.state.db = await asyncpg.connect(DATABASE_URL)


@app.on_event("shutdown")
async def shutdown():
    await app.state.db.close()


@app.get("/")
async def main():
    return FileResponse("public/index.html")


@app.get("/api/groups", response_model=List[Group])
async def get_groups():
    try:
        conn = await get_db_connection()
        rows = await conn.fetch('''
            SELECT g."ID_gruppa", g."Kurs", g.col_studentov, 
                   g."Fio_prepoda", g."dIscipline", c.casi
            FROM public.gruppa g
            JOIN public.casi c ON g."Id_casi" = c."Id_casi"
            ORDER BY g."ID_gruppa"
        ''')

        groups = []
        for row in rows:
            groups.append(Group(
                ID_gruppa=row['ID_gruppa'],
                Kurs=row['Kurs'],
                col_studentov=row['col_studentov'],
                Fio_prepoda=row['Fio_prepoda'],
                dIscipline=row['dIscipline'],
                casi=row['casi']
            ))

        return groups
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/api/groups/{id}", response_model=Group)
async def get_group(id: int):
    try:
        conn = await get_db_connection()
        row = await conn.fetchrow('''
            SELECT g."ID_gruppa", g."Kurs", g.col_studentov, 
                   g."Fio_prepoda", g."dIscipline", c.casi
            FROM public.gruppa g
            JOIN public.casi c ON g."Id_casi" = c."Id_casi"
            WHERE g."ID_gruppa" = $1
        ''', id)

        if not row:
            raise HTTPException(status_code=404, detail="Группа не найдена")

        return Group(
            ID_gruppa=row['ID_gruppa'],
            Kurs=row['Kurs'],
            col_studentov=row['col_studentov'],
            Fio_prepoda=row['Fio_prepoda'],
            dIscipline=row['dIscipline'],
            casi=row['casi']
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.post("/api/groups", response_model=Group)
async def create_group(group: GroupCreate):
    try:
        conn = await get_db_connection()

        # Сначала создаем запись в casi
        casi_id = await conn.fetchval(
            'INSERT INTO public.casi (casi) VALUES ($1) RETURNING "Id_casi"',
            group.casi
        )

        # Затем создаем группу
        group_id = await conn.fetchval('''
            INSERT INTO public.gruppa ("Kurs", col_studentov, "Fio_prepoda", "dIscipline", "Id_casi")
            VALUES ($1, $2, $3, $4, $5) RETURNING "ID_gruppa"
        ''', group.Kurs, group.col_studentov, group.Fio_prepoda,
                                       group.dIscipline, casi_id)

        return Group(
            ID_gruppa=group_id,
            **group.dict()
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.put("/api/groups/{id}", response_model=Group)
async def edit_group(id: int, group: GroupCreate):
    try:
        conn = await get_db_connection()

        # Получаем Id_casi для группы
        casi_id = await conn.fetchval(
            'SELECT "Id_casi" FROM public.gruppa WHERE "ID_gruppa" = $1',
            id
        )

        if not casi_id:
            raise HTTPException(status_code=404, detail="Группа не найдена")

        # Обновляем casi
        await conn.execute(
            'UPDATE public.casi SET casi = $1 WHERE "Id_casi" = $2',
            group.casi, casi_id
        )

        # Обновляем группу
        await conn.execute('''
            UPDATE public.gruppa 
            SET "Kurs" = $1, col_studentov = $2, "Fio_prepoda" = $3, 
                "dIscipline" = $4
            WHERE "ID_gruppa" = $5
        ''', group.Kurs, group.col_studentov, group.Fio_prepoda,
                           group.dIscipline, id)

        return Group(ID_gruppa=id, **group.dict())
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.delete("/api/groups/{id}")
async def delete_group(id: int):
    try:
        conn = await get_db_connection()

        # Получаем Id_casi для удаления
        casi_id = await conn.fetchval(
            'SELECT "Id_casi" FROM public.gruppa WHERE "ID_gruppa" = $1',
            id
        )

        if not casi_id:
            raise HTTPException(status_code=404, detail="Группа не найдена")

        # Удаляем группу
        await conn.execute(
            'DELETE FROM public.gruppa WHERE "ID_gruppa" = $1',
            id
        )

        # Удаляем запись в casi
        await conn.execute(
            'DELETE FROM public.casi WHERE "Id_casi" = $1',
            casi_id
        )

        return {"message": "Группа удалена"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/api/groups/export/excel")
async def export_groups_to_excel():
    try:
        conn = await get_db_connection()
        rows = await conn.fetch('''
            SELECT g."ID_gruppa", g."Kurs", g.col_studentov, 
                   g."Fio_prepoda", g."dIscipline", c.casi
            FROM public.gruppa g
            JOIN public.casi c ON g."Id_casi" = c."Id_casi"
            ORDER BY g."ID_gruppa"
        ''')

        # Создаем Excel книгу
        wb = Workbook()
        ws = wb.active
        ws.title = "Группы"

        # Заголовки столбцов
        headers = ["ID", "Курс", "Количество студентов", "ФИО преподавателя", "Дисциплина", "Часы"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")

        # Данные
        for row_idx, row in enumerate(rows, 2):
            ws.cell(row=row_idx, column=1, value=row['ID_gruppa'])
            ws.cell(row=row_idx, column=2, value=row['Kurs'])
            ws.cell(row=row_idx, column=3, value=row['col_studentov'])
            ws.cell(row=row_idx, column=4, value=row['Fio_prepoda'])
            ws.cell(row=row_idx, column=5, value=row['dIscipline'])
            ws.cell(row=row_idx, column=6, value=row['casi'])

        # Авто-ширина столбцов
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 2) * 1.2
            ws.column_dimensions[column_letter].width = adjusted_width

        # Сохраняем во временный файл
        with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp:
            wb.save(tmp.name)
            tmp_filename = tmp.name

        # Генерируем имя файла с датой
        current_date = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        filename = f"groups_export_{current_date}.xlsx"

        return FileResponse(
            path=tmp_filename,
            filename=filename,
            media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=8000)