export interface Settings {
  logo_url: string;
  header_text: string;
  university_name: string;
  campus_address: string;
  campus_slogan: string;
  bg_image_url: string;
}

export interface Prodi {
  id: number;
  name: string;
}

export interface StudentData {
  name: string;
  nim: string;
  prodi: string;
  address: string;
  photo: string;
}
