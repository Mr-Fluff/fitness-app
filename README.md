# Fitness app

The installable page for Fitness, a training log kept in your own Google Sheet. It's built from a private repo
(`npm run build-app` there) and served by GitHub Pages. It has no data and no keys: it talks to your Sheet's Apps
Script, and your link (`?api=…&key=…`) tells it which one and who you are, once; your phone remembers it.

Exercise data: [free-exercise-db](https://github.com/yuhonas/free-exercise-db) (public domain).
