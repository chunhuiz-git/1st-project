# Todo App

A full-stack todo app with a React frontend and Node.js/Express backend.

## Structure

```
├── client/   # React frontend (port 3000)
└── server/   # Express API (port 3001)
```

## Running locally

**Backend:**
```bash
cd server && npm install && npm start
```

**Frontend** (new terminal):
```bash
cd client && npm install && npm start
```

Open http://localhost:3000

## API

| Method | Path           | Description    |
|--------|----------------|----------------|
| GET    | /api/todos     | List all todos |
| POST   | /api/todos     | Create a todo  |
| PATCH  | /api/todos/:id | Toggle done    |
| DELETE | /api/todos/:id | Delete a todo  |
