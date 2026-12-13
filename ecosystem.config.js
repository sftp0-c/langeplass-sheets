module.exports = {
  apps: [
    {
      name: 'sheets',
      script: 'server.js',
      cwd: __dirname,
      instances: 1,          // ВАЖНО: ровно один процесс.
      exec_mode: 'fork',     // sql.js держит базу в памяти — два процесса затрут друг друга.
      autorestart: true,
      max_restarts: 10,
      restart_delay: 3000,
      max_memory_restart: '512M',
      env: {
        NODE_ENV: 'production',
      },
      // .env подхватывается автоматически, если лежит рядом
      env_file: '.env',
      out_file: 'logs/out.log',
      error_file: 'logs/error.log',
      merge_logs: true,
      time: true,
    },
  ],
};
