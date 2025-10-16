from pydantic import BaseModel
from datetime import date
from typing import Optional

class CreateChessPlayer(BaseModel):
    surname: str
    birth_date: date
    country: str
    rank: str
    tournament_name: str
    tournament_date: date
    placement: int

class ChessPlayer(CreateChessPlayer):
    id: int