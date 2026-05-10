package main

import "fmt"

type Currency int

const (
	USD Currency = iota
	EUR
	GMB
	RMP
)

func main() {
	var a = [3]int{1, 2, 3}
	var b = [3]int{1, 2}
	q := [3]int{1, 2, 3}

	fmt.Println(a)
	fmt.Println(b)
	fmt.Printf("%T\n", q)
}
