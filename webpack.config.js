const path = require('path');
const HtmlWebpackPlugin = require('html-webpack-plugin');
const devCerts = require('office-addin-dev-certs');

module.exports = async (env, options) => {
  const dev = options.mode === 'development';
  
  const config = {
    entry: {
      taskpane: './src/taskpane/taskpane.ts',
      commands: './src/commands/commands.ts'
    },
    output: {
      path: path.resolve(__dirname, 'dist'),
      filename: '[name].js',
      clean: true
    },
    resolve: {
      extensions: ['.ts', '.tsx', '.js']
    },
    module: {
      rules: [
        {
          test: /\.tsx?$/,
          use: 'ts-loader',
          exclude: /node_modules/
        },
        {
          test: /\.css$/,
          use: ['style-loader', 'css-loader']
        }
      ]
    },
    plugins: [
      new HtmlWebpackPlugin({
        template: './src/taskpane/taskpane.html',
        filename: 'taskpane.html',
        chunks: ['taskpane']
      }),
      new HtmlWebpackPlugin({
        template: './src/commands/commands.html',
        filename: 'commands.html',
        chunks: ['commands']
      })
    ]
  };
  
  if (dev) {
    config.devtool = 'source-map';
    config.devServer = {
      static: {
        directory: path.join(__dirname, 'dist')
      },
      port: 3000,
      https: await devCerts.getHttpsServerOptions(),
      headers: {
        'Access-Control-Allow-Origin': '*'
      }
    };
  }
  
  return config;
};
