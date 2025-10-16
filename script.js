const API_URL = '/players';

let editingPlayerId = null;

document.addEventListener('DOMContentLoaded', function() {
    loadPlayers();

    document.getElementById('playerForm').addEventListener('submit', function(e) {
        e.preventDefault();
        if (editingPlayerId) {
            updatePlayer(editingPlayerId);
        } else {
            addPlayer();
        }
    });
});

async function loadPlayers() {
    try {
        const response = await fetch(API_URL);
        const players = await response.json();
        displayPlayers(players);
    } catch (error) {
        console.error('Error loading players:', error);
    }
}

// Добавьте эту функцию в script.js
async function exportPlayer(playerId) {
    try {
        const response = await fetch(`/export/player/${playerId}`);
        if (response.ok) {
            // Создаем временную ссылку для скачивания
            const blob = await response.blob();
            const url = window.URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.style.display = 'none';
            a.href = url;

            // Получаем имя файла из заголовков ответа
            const contentDisposition = response.headers.get('content-disposition');
            let filename = `chess_player_${playerId}.docx`;
            if (contentDisposition) {
                const filenameMatch = contentDisposition.match(/filename="(.+)"/);
                if (filenameMatch.length === 2) {
                    filename = filenameMatch[1];
                }
            }

            a.download = filename;
            document.body.appendChild(a);
            a.click();
            window.URL.revokeObjectURL(url);
            document.body.removeChild(a);
        } else {
            console.error('Error exporting player:', response.status);
            alert('Error exporting player data');
        }
    } catch (error) {
        console.error('Error exporting player:', error);
        alert('Error exporting player data');
    }
}

// Обновите функцию displayPlayers чтобы добавить кнопку экспорта
function displayPlayers(players) {
    const container = document.getElementById('playersList');

    if (players.length === 0) {
        container.innerHTML = `
            <div class="empty-state">
                <div>♟️</div>
                <h3>No players yet</h3>
                <p>Add your first chess player to get started</p>
            </div>
        `;
        return;
    }

    container.innerHTML = players.map(player => `
        <div class="player-card" data-id="${player.id}">
            <div class="player-header">
                <div class="player-name">${player.surname}</div>
                <div class="player-rank">${player.rank}</div>
            </div>
            <div class="player-details">
                <div class="detail-item">
                    <span class="detail-label">Country:</span>
                    <span class="detail-value">${player.country}</span>
                </div>
                <div class="detail-item">
                    <span class="detail-label">Birth Date:</span>
                    <span class="detail-value">${new Date(player.birth_date).toLocaleDateString()}</span>
                </div>
                <div class="detail-item">
                    <span class="detail-label">Tournament:</span>
                    <span class="detail-value">${player.tournament_name}</span>
                </div>
                <div class="detail-item">
                    <span class="detail-label">Tournament Date:</span>
                    <span class="detail-value">${new Date(player.tournament_date).toLocaleDateString()}</span>
                </div>
                <div class="detail-item">
                    <span class="detail-label">Placement:</span>
                    <span class="detail-value">${player.placement} place</span>
                </div>
            </div>
            <div class="player-actions">
                <button class="btn btn-edit" onclick="editPlayer(${player.id})">Edit</button>
                <button class="btn btn-export" onclick="exportPlayer(${player.id})">Export to Word</button>
                <button class="btn btn-excel" onclick="exportPlayerToExcel(${player.id})">Export to Excel</button>
                <button class="btn btn-delete" onclick="deletePlayer(${player.id})">Delete</button>
            </div>
        </div>
    `).join('');
}

async function addPlayer() {
    const form = document.getElementById('playerForm');
    const formData = new FormData(form);

    const playerData = {
        surname: formData.get('surname'),
        birth_date: formData.get('birth_date'),
        country: formData.get('country'),
        rank: formData.get('rank'),
        tournament_name: formData.get('tournament_name'),
        tournament_date: formData.get('tournament_date'),
        placement: parseInt(formData.get('placement'))
    };

    try {
        const response = await fetch(API_URL, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
            },
            body: JSON.stringify(playerData)
        });

        if (response.ok) {
            form.reset();
            loadPlayers();
        }
    } catch (error) {
        console.error('Error adding player:', error);
    }
}

async function editPlayer(playerId) {
    try {
        const response = await fetch(`${API_URL}/${playerId}`);
        const player = await response.json();

        document.getElementById('surname').value = player.surname;
        document.getElementById('birth_date').value = player.birth_date;
        document.getElementById('country').value = player.country;
        document.getElementById('rank').value = player.rank;
        document.getElementById('tournament_name').value = player.tournament_name;
        document.getElementById('tournament_date').value = player.tournament_date;
        document.getElementById('placement').value = player.placement;

        editingPlayerId = playerId;
        document.querySelector('button[type="submit"]').textContent = 'Update Player';

        document.getElementById('surname').focus();
    } catch (error) {
        console.error('Error loading player for edit:', error);
    }
}

async function updatePlayer(playerId) {
    const form = document.getElementById('playerForm');
    const formData = new FormData(form);

    const playerData = {
        surname: formData.get('surname'),
        birth_date: formData.get('birth_date'),
        country: formData.get('country'),
        rank: formData.get('rank'),
        tournament_name: formData.get('tournament_name'),
        tournament_date: formData.get('tournament_date'),
        placement: parseInt(formData.get('placement'))
    };

    try {
        const response = await fetch(`${API_URL}/${playerId}`, {
            method: 'PUT',
            headers: {
                'Content-Type': 'application/json',
            },
            body: JSON.stringify(playerData)
        });

        if (response.ok) {
            form.reset();
            editingPlayerId = null;
            document.querySelector('button[type="submit"]').textContent = 'Add Player';
            loadPlayers();
        }
    } catch (error) {
        console.error('Error updating player:', error);
    }
}

async function deletePlayer(playerId) {
    if (!confirm('Are you sure you want to delete this player?')) {
        return;
    }

    try {
        const response = await fetch(`${API_URL}/${playerId}`, {
            method: 'DELETE'
        });

        if (response.ok) {
            loadPlayers();
        }
    } catch (error) {
        console.error('Error deleting player:', error);
    }
}
async function exportToExcel() {
    try {
        const response = await fetch('/export/players/excel');
        if (response.ok) {
            // Создаем временную ссылку для скачивания
            const blob = await response.blob();
            const url = window.URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.style.display = 'none';
            a.href = url;

            // Получаем имя файла из заголовков ответа
            const contentDisposition = response.headers.get('content-disposition');
            let filename = `chess_players_export.xlsx`;
            if (contentDisposition) {
                const filenameMatch = contentDisposition.match(/filename="(.+)"/);
                if (filenameMatch.length === 2) {
                    filename = filenameMatch[1];
                }
            }

            a.download = filename;
            document.body.appendChild(a);
            a.click();
            window.URL.revokeObjectURL(url);
            document.body.removeChild(a);
        } else {
            console.error('Error exporting to Excel:', response.status);
            alert('Error exporting players data to Excel');
        }
    } catch (error) {
        console.error('Error exporting to Excel:', error);
        alert('Error exporting players data to Excel');
    }
}
async function exportPlayerToExcel(playerId) {
    try {
        const response = await fetch(`/export/player/${playerId}/excel`);
        if (response.ok) {
            // Создаем временную ссылку для скачивания
            const blob = await response.blob();
            const url = window.URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.style.display = 'none';
            a.href = url;

            // Получаем имя файла из заголовков ответа
            const contentDisposition = response.headers.get('content-disposition');
            let filename = `chess_player_${playerId}.xlsx`;
            if (contentDisposition) {
                const filenameMatch = contentDisposition.match(/filename="(.+)"/);
                if (filenameMatch.length === 2) {
                    filename = filenameMatch[1];
                }
            }

            a.download = filename;
            document.body.appendChild(a);
            a.click();
            window.URL.revokeObjectURL(url);
            document.body.removeChild(a);
        } else {
            console.error('Error exporting player to Excel:', response.status);
            alert('Error exporting player data to Excel');
        }
    } catch (error) {
        console.error('Error exporting player to Excel:', error);
        alert('Error exporting player data to Excel');
    }
}