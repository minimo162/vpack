この ffmpeg.exe について
========================
手順パックの作成だけに使う、機能を絞った ffmpeg です（インストール不要、この 1 ファイルで動きます）。

- もと: FFmpeg 7.1.1（https://ffmpeg.org/releases/ffmpeg-7.1.1.tar.xz）
- 組み込んだライブラリ: x264（stable、https://code.videolan.org/videolan/x264）、LAME 3.100（https://lame.sourceforge.io/）、zlib 1.3.1（https://zlib.net/）
- ライセンス: x264 を含むため、全体として GNU GPL v2 以降。FFmpeg・LAME・zlib の各ライセンスにも従う。
- 作り方: 開発用の dev\build_ffmpeg_min.sh（MinGW-w64 gcc 16 でビルド）。入っている機能は ffmpeg.exe -buildconf で確かめられる。
- 入っている主な機能: H.264／HEVC／AV1／VP9 の読み込み、H.264（x264）・MP3（LAME）・PNG・JPEG の書き出し、
  差分の計算に使うフィルタ（tblend・blend・extractplanes・scale など）。ネットワーク機能は入れていない。
