from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import HTMLResponse, Response
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from typing import List, Dict
from datetime import date
import os
from docx import Document
import io
import pandas as pd
from models import ChessPlayer, CreateChessPlayer

app = FastAPI(title="Chess Tournament Management System")

app.mount("/static", StaticFiles(directory="static"), name="static")
templates = Jinja2Templates(directory="templates")

players_list = []


@app.get("/export/players/excel")
async def export_players_to_excel():
    """Экспорт всех игроков в Excel файл"""
    try:
        if not players_list:
            raise HTTPException(status_code=404, detail="No players found")

        # Преобразуем данные в DataFrame
        data = []
        for player in players_list:
            data.append({
                'ID': player.id,
                'Surname': player.surname,
                'Birth Date': player.birth_date.strftime("%d.%m.%Y"),
                'Country': player.country,
                'Rank': player.rank,
                'Tournament Name': player.tournament_name,
                'Tournament Date': player.tournament_date.strftime("%d.%m.%Y"),
                'Placement': player.placement
            })

        df = pd.DataFrame(data)

        # Создаем Excel файл в памяти
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Chess Players', index=False)

            # Получаем workbook и worksheet для форматирования
            workbook = writer.book
            worksheet = writer.sheets['Chess Players']

            # Авто-ширина колонок
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2)
                worksheet.column_dimensions[column_letter].width = adjusted_width

        output.seek(0)

        # Возвращаем Response с содержимым файла
        filename = f"chess_players_export_{date.today().strftime('%Y%m%d')}.xlsx"

        return Response(
            content=output.getvalue(),
            media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"'
            }
        )

    except Exception as e:
        print(f"Error exporting players to Excel: {str(e)}")
        raise HTTPException(status_code=500, detail=f"Excel export failed: {str(e)}")


@app.get("/export/player/{player_id}/excel")
async def export_single_player_to_excel(player_id: int):
    """Экспорт одного игрока в Excel файл"""
    try:
        # Находим игрока
        player = None
        for p in players_list:
            if p.id == player_id:
                player = p
                break

        if not player:
            raise HTTPException(status_code=404, detail="Player not found")

        # Создаем данные для одного игрока
        data = [{
            'ID': player.id,
            'Surname': player.surname,
            'Birth Date': player.birth_date.strftime("%d.%m.%Y"),
            'Country': player.country,
            'Rank': player.rank,
            'Tournament Name': player.tournament_name,
            'Tournament Date': player.tournament_date.strftime("%d.%m.%Y"),
            'Placement': player.placement
        }]

        df = pd.DataFrame(data)

        # Создаем Excel файл в памяти
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Chess Player', index=False)

            # Получаем workbook и worksheet для форматирования
            workbook = writer.book
            worksheet = writer.sheets['Chess Player']

            # Авто-ширина колонок
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2)
                worksheet.column_dimensions[column_letter].width = adjusted_width

        output.seek(0)

        # Возвращаем Response с содержимым файла
        filename = f"chess_player_{player.surname}_{player_id}.xlsx"

        return Response(
            content=output.getvalue(),
            media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"'
            }
        )

    except Exception as e:
        print(f"Error exporting player to Excel: {str(e)}")
        raise HTTPException(status_code=500, detail=f"Excel export failed: {str(e)}")

def create_document_template(player: ChessPlayer) -> Document:
    """Создает документ Word на основе шаблона"""
    doc = Document()

    # Заголовок
    title = doc.add_heading('ЗАЯВКА НА УЧАСТИЕ В ТУРНИРЕ', 0)

    # Пустая строка
    doc.add_paragraph()

    # Обращение
    doc.add_paragraph('Уважаемые господа,')
    doc.add_paragraph()

    # Информация о шахматисте
    player_info = doc.add_paragraph()
    player_info.add_run('Настоящим информирую Вас, что шахматист: ')
    player_info.add_run('____________').bold = True
    player_info.add_run(f'{player.surname}')
    player_info.add_run('____________;').bold = True

    # Примечание
    note = doc.add_paragraph(
        '                                                                                (фамилия, имя)')

    doc.add_paragraph()

    # Турнир
    tournament = doc.add_paragraph()
    tournament.add_run('изъявляет желание принять участие в турнире: ')
    tournament.add_run('_____').bold = True
    tournament.add_run(f'{player.tournament_name}')
    tournament.add_run('_________;').bold = True

    # Примечание к турниру
    tournament_note = doc.add_paragraph(
        '                                                                                    (название турнира)')

    doc.add_paragraph()

    # Дата турнира
    doc.add_paragraph('Дата проведения турнира:')
    tournament_date_para = doc.add_paragraph()
    tournament_date_para.add_run('____________________').bold = True
    tournament_date = player.tournament_date.strftime("%d.%m.%Y")
    tournament_date_para.add_run(f'{tournament_date}')
    tournament_date_para.add_run('_________________;').bold = True

    # Примечание к дате
    date_note = doc.add_paragraph(
        '                                                                                    (указать даты)')

    doc.add_paragraph()

    # Характеристики
    doc.add_paragraph('Характеристики шахматиста (согласно спортивным документам):')
    doc.add_paragraph()

    # Дата рождения
    birth_para = doc.add_paragraph()
    birth_para.add_run('- дата рождения ')
    birth_para.add_run('____________').bold = True
    birth_date = player.birth_date.strftime("%d.%m.%Y")
    birth_para.add_run(f'{birth_date}')
    birth_para.add_run('______________;').bold = True

    doc.add_paragraph()

    # Страна
    country_para = doc.add_paragraph()
    country_para.add_run('- страна ')
    country_para.add_run('__________________').bold = True
    country_para.add_run(f'{player.country}')
    country_para.add_run('________________;').bold = True

    doc.add_paragraph()

    # Разряд
    placement_para = doc.add_paragraph()
    placement_para.add_run('- спортивный разряд (звание) ')
    placement_para.add_run('_______').bold = True
    placement_para.add_run(f'{player.placement}')
    placement_para.add_run('_______;').bold = True

    doc.add_paragraph()
    doc.add_paragraph()

    # Подпись
    doc.add_paragraph('С правилами турнира ознакомлен и обязуюсь их соблюдать.')
    doc.add_paragraph()
    doc.add_paragraph('С уважением,')
    doc.add_paragraph()
    doc.add_paragraph()

    # Подпись шахматиста
    signature = doc.add_paragraph()
    signature.add_run('____________').bold = True
    signature.add_run(f'{player.surname}')
    signature.add_run('_____________').bold = True

    return doc


@app.get("/", response_class=HTMLResponse)
async def read_root(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


@app.get("/players")
async def get_players() -> List:
    return players_list


@app.get("/players/{player_id}")
async def get_player(player_id: int) -> ChessPlayer:
    for player in players_list:
        if player_id == player.id:
            return player
    raise HTTPException(status_code=404, detail="Player not found")


@app.post("/players")
async def add_player(player: CreateChessPlayer) -> ChessPlayer:
    new_id = len(players_list) + 1

    player_response = ChessPlayer(
        id=new_id,
        surname=player.surname,
        birth_date=player.birth_date,
        country=player.country,
        rank=player.rank,
        tournament_name=player.tournament_name,
        tournament_date=player.tournament_date,
        placement=player.placement
    )

    players_list.append(player_response)
    return player_response


@app.put("/players/{player_id}")
async def edit_player(player_id: int, player_data: CreateChessPlayer) -> ChessPlayer:
    for index, player in enumerate(players_list):
        if player_id == player.id:
            edited_player = ChessPlayer(
                id=player.id,
                surname=player_data.surname,
                birth_date=player_data.birth_date,
                country=player_data.country,
                rank=player_data.rank,
                tournament_name=player_data.tournament_name,
                tournament_date=player_data.tournament_date,
                placement=player_data.placement
            )

            players_list[index] = edited_player
            return edited_player
    raise HTTPException(status_code=404, detail="Player not found")


@app.delete("/players/{player_id}")
async def delete_player(player_id: int) -> Dict:
    for index, player in enumerate(players_list):
        if player_id == player.id:
            del players_list[index]
            return {"data": "Player deleted"}

    raise HTTPException(status_code=404, detail="Player not found")


@app.get("/export/player/{player_id}")
async def export_player_to_word(player_id: int):
    """Экспорт информации о шахматисте в Word документ"""
    try:
        # Находим игрока
        player = None
        for p in players_list:
            if p.id == player_id:
                player = p
                break

        if not player:
            raise HTTPException(status_code=404, detail="Player not found")

        # Создаем документ с шаблоном
        doc = create_document_template(player)

        # Создаем поток в памяти для файла
        file_stream = io.BytesIO()
        doc.save(file_stream)
        file_stream.seek(0)

        filename = f"chess_player_{player.surname}_{player_id}.docx"

        # Возвращаем Response с содержимым файла
        return Response(
            content=file_stream.getvalue(),
            media_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"'
            }
        )

    except Exception as e:
        print(f"Error exporting player: {str(e)}")
        raise HTTPException(status_code=500, detail=f"Export failed: {str(e)}")


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=8000)